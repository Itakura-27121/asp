<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfj70/default_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuIFrame_upload.asp
'*  機能概要    : アップロード処理のファイルアップロード開始処理
'*  備考        : レイヤ内インラインフレームのファイル
'*              : アップロードの処理では、通常のRequestを使用できないことに注意
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    
    '--------------------------------------------------------
    ' 変数初期化(フォーム情報は通常のRequestから取得できない)
    '--------------------------------------------------------
    apPostedData    = Request.BinaryRead(Request.TotalBytes)
    apstrLogName    = afGetStrFormData(apPostedData, "hidLogName")
    apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    ' セッションチェック不可
    '--------------------------------------------------------
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asUploadMain()
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateHtml_Upload()
    
Sub asUploadMain()
'************************************************************************
'*  関数名      : Sub asUploadMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xstrWorkPath     '作業フォルダパス
    Dim xstrFileName     'アップロードファイル名
    Dim xstrFilePath     'アップロードファイルパス
    
    '実行日時取得
    apstrExecuteTime = cfSetDatetime()
    
    '作業フォルダパス取得
    xstrWorkPath = Server.MapPath(LOAD_MAPPATH)
    xstrWorkPath = xstrWorkPath & "\Tmpfile\"
    xstrWorkPath = xstrWorkPath & "apcsv"
    xstrWorkPath = xstrWorkPath & Right("00000000" & aplngLogonKigyoCd, 8)
    xstrWorkPath = xstrWorkPath & Right("0000" & aplngLogonTenpoCd, 4)
    xstrWorkPath = xstrWorkPath & cfFormatDateTime_YYYYMMDDHHMMSS(apstrExecuteTime)
    xstrWorkPath = xstrWorkPath & apstrComType
    xstrWorkPath = xstrWorkPath & ASPIT_TYPE
    
    '--------------------------------------------------
    ' アップロードファイル保存処理
    '--------------------------------------------------
    If Not afSaveUploadFile(apPostedData, xstrWorkPath, xstrFileName, xstrFilePath) Then
        apintResultCode  = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' テーブル登録処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If Not afInsertLogTable(xstrFileName, apstrShoriId) Then
            apintResultCode  = G_CON_RESULT_CODE_NG
            Exit Sub
        End If
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintResultCode  = G_CON_RESULT_CODE_NG
    End If
    
    If apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL Then
        '--------------------------------------------------
        ' アップロードバッチ開始処理
        '--------------------------------------------------
        If Not afExecuteBatch(xstrFilePath, apstrShoriId) Then
            apintResultCode  = G_CON_RESULT_CODE_NG
            Exit Sub
        End If
    End If
    
End Sub

Function afGetStrFormData(ByVal vPostedData, ByVal vName)
'************************************************************************
'*  関数名      : Function afGetStrFormData
'*  機能概要    : バイナリデータからのフォーム情報取得
'*  引数        : ByVal vPostedData : クライアントから送信されたバイナリデータ(IN)
'*              : ByVal vName       : Request名(IN)
'*  戻り値      : Request値
'*  備考        :
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim objBASP
    On Error Resume Next
    Set objBASP = Server.CreateObject("BASP21")
    afGetStrFormData = objBASP.Form(vPostedData, vName)
    Set objBASP = Nothing
End Function


Function afSaveUploadFile(ByVal vPostedData, ByVal vstrWorkPath, ByRef rstrFileName, ByRef rstrFilePath)
'************************************************************************
'*  関数名      : Function afSaveUploadFile
'*  機能概要    : アップロードファイル保存処理
'*  引数        : ByVal vPostedData : クライアントから送信されたバイナリデータ(IN)
'*              : ByVal vstrWorkPath : 作業フォルダパス(IN)
'*              : ByRef rstrFileName : アップロードファイル名(OUT)
'*              : ByRef rstrFilePath : アップロードファイルパス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : <input type="file" name="uploadFile1">でアップロードされたファイルの保存
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Const X_CON_FORM_NAME = "uploadFile1"
    Dim objFSO
    Dim objBASP
    Dim xWriteLen
    
    afSaveUploadFile = False
    
On Error Resume Next
    
    '作業フォルダ作成
    Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
    If Not(objFSO.FolderExists(vstrWorkPath)) Then
        objFSO.CreateFolder(vstrWorkPath)
    End If
    Set objFSO = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "作業フォルダ作成に失敗:" & err.Description)
        Set objNTFile = Nothing
        Exit Function
    End If
    
    'ファイルサイズ確認
    Set objBASP  = Server.CreateObject("BASP21")
    If objBASP.FormFileSize(vPostedData,X_CON_FORM_NAME) = 0 Then
        Call csWriteErrorLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "ファイルアップロードに失敗:空ファイル")
        Set objBASP = Nothing
        Exit Function
    End If
    
    'ファイル名取得
    rstrFileName = objBASP.FormFileName(vPostedData,X_CON_FORM_NAME)
    If err <> 0 Then
        Call csWriteErrorLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "ファイル名取得に失敗:" & err.Description)
        Set objBASP = Nothing
        Exit Function
    End If
    If rstrFileName = "" Then
        Call csWriteErrorLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "ファイル名取得に失敗:空ファイル")
        Set objBASP = Nothing
        Exit Function
    End If
    If InstrRev(rstrFileName, "\") <> 0 Then
        If rstrFileName <> Mid(rstrFileName, InstrRev(rstrFileName, "\")) Then
            rstrFileName = Mid(rstrFileName, InstrRev(rstrFileName, "\") + 1)
        End If
    End If
    
    'アップロードファイル保存
    rstrFilePath = vstrWorkPath & "\" & rstrFileName
    xWriteLen = objBASP.FormSaveAs(vPostedData,X_CON_FORM_NAME, rstrFilePath)
    If err <> 0 Then
        Call csWriteErrorLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "ファイルアップロードに失敗:" & err.Description)
        Set objBASP = Nothing
        Exit Function
    End If
    Set objBASP = Nothing
    
    Call csWriteDebugLog("afSaveUploadFile(kensakuIFrame_upload.asp)", "ファイルアップロード完了：xWriteLen＝" & xWriteLen & "，rstrFilePath＝" & rstrFilePath)
    
    afSaveUploadFile = True
    
End Function


Function afInsertLogTable(ByVal vstrFileName, ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : テーブル登録処理
'*  引数        : ByVal vstrFileName : 処理対象ﾌｧｲﾙ名(IN)
'*              : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim apTenpoCd 
    apTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd, apblnConst_DebugMode)
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_アップロードログF]"
    xSql = xSql & "([実行日時]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ログオン利用者区分]"
    xSql = xSql & ",[作業ユーザ企業CD]"
    xSql = xSql & ",[作業ユーザ店舗CD]"
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ",[ファイル名]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(apstrExecuteTime, 19)            '実行日時:Varchar(19)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Trim(Session(apstrLogName)), 6)            'ProgramId:Varchar(19)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             '実行ﾕｰｻﾞID:Varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apstrComType, 4, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 3, 0)                         '処理ｽﾃｰﾀｽ:Numeric(3, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vstrFileName, 200)               '処理対象ﾌｧｲﾙ名:Varchar(200)
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(kensakuIFrame_upload.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(kensakuIFrame_upload.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function


Function afExecuteBatch(ByVal vstrFilePath, ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : ByVal vstrFilePath : アップロードファイルパス(IN)
'*              : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'Dummy.exe (指定ﾌｧｲﾙﾊﾟｽ) (処理ID) (SessionID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TMPJ70\TMPJ70.exe"
    xExe = xExe & " """ & vstrFilePath & """"
    xExe = xExe & " """ & vstrShoriId & """"
    xExe = xExe & " """ & Session.SessionID & """"
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        apintResultCode  = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afExecuteBatch(kensakuIFrame_upload.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function

Sub asCreateHtml_Upload()
'************************************************************************
'*  関数名      : Sub asCreateFowardingHtml()
'*  機能概要    : アップロード処理後画面を作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    'インラインフレーム内HTMLを作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<link rel="StyleSheet" type="text/css" href="<% cwStr(apstrSystemCss) %>">
<link rel="StyleSheet" type="text/css" href="<% cwStr(apstrProgramCss) %>">
<!--[if lte IE 9]>
<link rel="StyleSheet" type="text/css" href="<% cwStr(COMMON_LTE_IE9_CSS) %>">
<![endif]-->
<title><% cwStr(P_CON_TITLE_BROWSER)%></title>
</head>
<body>
<%
    If apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL Then
        'アップロード履歴画面へ転送
%>
<script type="text/javascript">
<!--
window.onload = function() {
    parent.asOpenPopupUploadHistoryLayer("<% cwStr(apstrShoriId) %>");
}
// -->
</script>
<%
    Else
        'エラーメッセージ表示HTMLを作成
%>

<table width="100%" height="70%">
<tr>
    <td class="forMessage cell_center">
        <% cwStr(MSG_ERR040) %>
    </td>
</tr>
</table>
<%
    End If
%>
</body>
</html>
<%
End Sub
%>
