<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.12.19 vbs_ajax_upload.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="./include_core.asp"-->
<!--#INCLUDE FILE="./vbs_vbscript_sub.asp"-->
<%
Response.Clear()
'************************************************************************
'*  モジュール名    : vbs_ajax_upload.asp
'*  機能概要        : 汎用ファイルアップロード処理時のajax処理
'*  備考            : js_common.jsの「cfCreateUploaderObj」と対応
'*  更新履歴        : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
'【アップロード用】
Dim apstrExecuteTime    '実行日時
Dim apPostedData        '送信されたデータ
Dim apstrWorkCreateDate 'ワーク作成日時
Dim apstrMethod         '処理（"upload" or "loadFile"）
Dim apstrFileId         'ファイルID
Dim apstrWorkFolder     '仮アップロードの作業フォルダ
Dim apstrFileName       '仮アップロードのファイル名
Dim apstrReferUrl       '参照用URL
Dim apstrFileSize       'ファイルサイズ
Dim aplngResultCode
    
    '--------------------------------------------------------
    ' 変数初期化(フォーム情報は通常のRequestから取得できない)
    '--------------------------------------------------------
    apstrExecuteTime    = cfSetDatetime()
    apPostedData        = Request.BinaryRead(Request.TotalBytes)
    agstrLogName        = afGetStrFormData("procid")
    apstrWorkCreateDate = afGetStrFormData("workCreateDate")
    apstrMethod         = afGetStrFormData("method")
    Select Case apstrMethod
    Case "upload"
        apstrFileName   = afGetStrFormData("fileName")
    Case "loadFile"
        apstrFileId     = afGetStrFormData("fileId")
    End Select
    'agblnDebugMode = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Select Case apstrMethod
    Case "upload"
        Call asUploadMain()
    Case "loadFile"
        Call asLoadUploadedFile()
    End Select
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""lngResultCode"" : " & aplngResultCode
    Select Case apstrMethod
    Case "upload"
        Response.Write ",""strWorkFolder"" : """ & apstrWorkFolder & """"
        Response.Write ",""strFileName"" : """ & apstrFileName & """"
        Response.Write ",""strReferUrl"" : """ & apstrReferUrl & """"
    Case "loadFile"
        Response.Write ",""strFileName"" : """ & apstrFileName & """"
        Response.Write ",""strFileSize"" : """ & apstrFileSize & """"
        Response.Write ",""strReferUrl"" : """ & apstrReferUrl & """"
    End Select
    Response.Write "}"
    
Sub asUploadMain()
'************************************************************************
'*  関数名      : Sub asUploadMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
    Dim xstrWorkPath     '作業フォルダパス
    Dim xstrFilePath     'アップロードファイルパス
    Dim objFSO
    
    '作業フォルダパス取得（『/tmpfile/ワーク作成日時_SessionID』。ファイルサーバに運ぶのは確定処理にて。）
    xstrWorkPath = cfGetUploadWorkPath(apstrWorkCreateDate, apstrWorkFolder)
On Error Resume Next
    '作業フォルダ作成
    Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
    If Not(objFSO.FolderExists(xstrWorkPath)) Then
        objFSO.CreateFolder(xstrWorkPath)
    End If
    Set objFSO = Nothing
On Error GoTo 0
    
    'アップロードファイルパス生成
    xstrFilePath = xstrWorkPath & apstrFileName
    '参照用URL
    apstrReferUrl = cfGetUploadWorkReferUrl(apstrWorkFolder, apstrFileName)
    
    '--------------------------------------------------
    ' アップロードファイル保存処理
    '--------------------------------------------------
    If Not afSaveUploadFile(xstrFilePath) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub
    
Sub asLoadUploadedFile()
'************************************************************************
'*  関数名      : Sub asLoadUploadedFile()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
    If cfConnectDatabase Then
        apstrFileName = ""
        apstrFileSize = ""
        apstrReferUrl = ""
        aplngResultCode = cfLoadUploadedFile(apstrWorkCreateDate, apstrFileId, apstrFileName, apstrFileSize, apstrReferUrl)
        
        Call cfCloseDatabase
    Else
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
End Sub

Function afGetStrFormData(ByVal vName)
'************************************************************************
'*  関数名      : Function afGetStrFormData
'*  機能概要    : バイナリデータからのフォーム情報取得
'*  引数        : ByVal vName       : Request名(IN)
'*  戻り値      : Request値
'*  備考        :
'*  更新履歴    : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
    Const X_CON_URI_DECODE = 5
    Dim objBASP
    On Error Resume Next
    Set objBASP = Server.CreateObject("BASP21")
    afGetStrFormData = objBASP.Base64(objBASP.Form(apPostedData, vName), X_CON_URI_DECODE)
    
    Set objBASP = Nothing
End Function


Function afSaveUploadFile(ByVal vstrFilePath)
'************************************************************************
'*  関数名      : Function afSaveUploadFile
'*  機能概要    : アップロードファイル保存処理
'*  引数        : ByVal vstrFilePath : アップロードファイルパス
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
    Const X_CON_FORM_NAME = "file"
    Dim objBASP
    Dim xWriteLen
    
    afSaveUploadFile = False
    
On Error Resume Next
    
    'ファイルサイズ確認
    Set objBASP  = Server.CreateObject("BASP21")
    If objBASP.FormFileSize(apPostedData,X_CON_FORM_NAME) = 0 Then
        Call csWriteErrorLog("afSaveUploadFile(vbs_ajax_upload.asp)", "ファイルアップロードに失敗:空ファイル")
        Set objBASP = Nothing
        Exit Function
    End If
    
    'アップロードファイル保存
    xWriteLen = objBASP.FormSaveAs(apPostedData,X_CON_FORM_NAME, vstrFilePath)
    If err <> 0 Then
        Call csWriteErrorLog("afSaveUploadFile(vbs_ajax_upload.asp)", "ファイルアップロードに失敗:" & err.Description)
        Set objBASP = Nothing
        Exit Function
    End If
    Set objBASP = Nothing
    
    Call csWriteDebugLog("afSaveUploadFile(vbs_ajax_upload.asp)", "ファイルアップロード完了：xWriteLen＝" & xWriteLen & "，vstrFilePath＝" & vstrFilePath)
    
    afSaveUploadFile = True
    
End Function
%>
