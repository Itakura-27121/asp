<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tzf900/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_insert.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                        = apRequestDataMap.GetStr("strLogName")
    apstrAnkenNum_Layer                 = apRequestDataMap.GetStr("strAnkenNumText_Layer")
    aplngReleasePhase_Layer             = apRequestDataMap.GetLng("lngReleasePhase_Layer",1)
    apstrKintoneID_Layer                = apRequestDataMap.GetStr("strKintoneID_Layer")
    apstrAnkenName_Layer                = apRequestDataMap.GetStr("strAnkenName_Layer")
    apstrTantoName_Layer                = apRequestDataMap.GetStr("strTantoName_Layer")
    aplngAnkenHoshuKubun_Layer          = apRequestDataMap.GetLng("lngAnkenHoshuKubun_Layer",0)
    apstrAnkenNaiyou_Layer              = apRequestDataMap.GetStr("strAnkenNaiyou_Layer")
    aplngHyoujyunKobetsuKubun_Layer     = apRequestDataMap.GetLng("lngHyoujyunKobetsuKubun_Layer",0)
    apKetugouDate                       = apRequestDataMap.GetStr("Ketugou")
    apTestDate                          = apRequestDataMap.GetStr("Test")
    apDemoDate                          = apRequestDataMap.GetStr("Demo")
    apHonbanDate                        = apRequestDataMap.GetStr("Honban")
    aplngDisplayCount                   = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                        = apRequestDataMap.GetBool("blnIsError")
    aplngCurrentPage                    = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou                     = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber                      = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")
    apstrAnkenNum_NenFrom               = apRequestDataMap.GetStr("strAnkenNum_NenFrom")
    aplngKensakuflg                     = apRequestDataMap.GetLng("lngKensakuflg_toMap",0)

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Function asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
   
    '--------------------------------------------------------
    ' 重複チェック
    '--------------------------------------------------------
    If Not afPreDuplicateCheck() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    If Not afInsertTable() Then
        Exit Sub
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

Function afPreDuplicateCheck()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ForInsert
'*  機能概要    : 重複チェック
'*  引数        : 無し
'*  戻り値      : True:重複なし(OK)、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xlngProtoTypeCode
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afPreDuplicateCheck = false
    
    '--------------------------------------------------------
    ' 重複チェック
    '--------------------------------------------------------
    Set xDBResult = afExistsAnkenKanriMaster()
    Select Case xDBResult.Code
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_DUPLICATE
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing

    afPreDuplicateCheck = true
    
End Function


Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDBResult
    
    afInsertTable = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "INSERT INTO [管理_案件マスタ]"
    xSql = xSql & "     ([案件NO]"
    xSql = xSql & "     ,[リリースフェーズ]"
    xSql = xSql & "     ,[KintoneID]"
    xSql = xSql & "     ,[案件名]"
    xSql = xSql & "     ,[主担当者名]"
    xSql = xSql & "     ,[案件保守区分]"
    xSql = xSql & "     ,[案件内容説明]"
    xSql = xSql & "     ,[標準個別区分]"
    xSql = xSql & "     ,[結合リリース日]"
    xSql = xSql & "     ,[テストリリース日]"
    xSql = xSql & "     ,[デモリリース日]"
    xSql = xSql & "     ,[本番リリース日]"
    xSql = xSql & "     ) "
    xSql = xSql & "VALUES"
    xSql = xSql & "     (?"
    xSql = xSql & "     ,?"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,?"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,?"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,ISNULL(?,'')"
    xSql = xSql & "     ,ISNULL(?,''))"
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,10)                       '案件No              , varchar(10)    
    Call xParameterList.addNumeric(aplngReleasePhase_Layer, 1, 0)                'リリースフェーズ    , numeric(1, 0)    
    Call xParameterList.addVarchar(apstrKintoneID_Layer,10)                     'KintoneID           , varchar(10)    
    Call xParameterList.addVarchar(apstrAnkenName_Layer,100)                    '案件名              , varchar(100)    
    Call xParameterList.addVarchar(apstrTantoName_Layer,20)                     '主担当者名          , varchar(20)    
    Call xParameterList.addNumeric(aplngAnkenHoshuKubun_Layer, 1, 0)            '案件保守区分        , numeric(1, 0)    
    Call xParameterList.addVarchar(apstrAnkenNaiyou_Layer,400)                  '案件内容説明        , varchar(400)    
    Call xParameterList.addNumeric(aplngHyoujyunKobetsuKubun_Layer,1, 0)        '標準個別区分        , numeric(1, 0)    
    Call xParameterList.addVarchar(apKetugouDate,10)                            '標準個別区分        , varchar(10)    
    Call xParameterList.addVarchar(apTestDate,10)                               'テストリリース日    , varchar(10)    
    Call xParameterList.addVarchar(apDemoDate,10)                               'デモリリース日      , varchar(10)    
    Call xParameterList.addVarchar(apHonbanDate,10)                             '本番リリース日      , varchar(10)    

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_insert.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
        Set xParameterList = Nothing
        Exit Function
    End Select   
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
	Set xParameterList = Nothing        
    afInsertTable = True
    
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_DUPLICATE
        xMessage = "<br>指定の案件No、リリースフェーズの案件情報は既に登録されています。</br>"
    Case Else
        'エラーメッセージ
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
, "hidstrAnkenNum_NenFrom_Layer"   : "<% cwStr(apstrAnkenNum_NenFrom) %>"
, "lngKensakuflg"   : "<% cwStr(aplngKensakuflg) %>"
}
<%
End Sub
%>
