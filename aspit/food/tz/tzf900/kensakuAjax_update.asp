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
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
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
    apstrAnkenNum_Layer                 = apRequestDataMap.GetStr("hidlblAnkenNumText_Layer")
    aplngReleasePhase_Layer             = apRequestDataMap.GetLng("hidlblReleasePhase_Layer",1)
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
    aplngCurrentPage                    = apRequestDataMap.GetLng("hidaplngCurrentPage_Layer", 1)
    aplngPageHoukou                     = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber                      = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")
    apstrAnkenNum_NenFrom               = apRequestDataMap.GetStr("strAnkenNum_NenFrom")
    aplngResultCode                     = G_CON_RESULT_CODE_NG
      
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
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
   
    '--------------------------------------------------------
    ' 更新対象データが存在するかチェック
    '--------------------------------------------------------
    If Not afPreExistUpdatecheck() Then
        '他ユーザによる削除 or エラーあり
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Sub
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

Function afPreExistUpdatecheck()
'************************************************************************
'*  関数名      : Function afPreExist_UpdateOtherUserCheck
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afPreExistUpdatecheck = False
     
    '--------------------------------------------------------
    ' 変更チェック
    '--------------------------------------------------------  
    Set xDBResult = afExistsAnkenKanriMaster()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        afPreExistUpdatecheck = True
    Case SQL_DATA_NONE
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTable = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE [管理_案件マスタ] SET "
    xSql = xSql & "      [KintoneID]         = ? "
    xSql = xSql & "     ,[案件名]            = ? "
    xSql = xSql & "     ,[主担当者名]        = ? "
    xSql = xSql & "     ,[案件保守区分]      = ? "
    xSql = xSql & "     ,[案件内容説明]      = ? "
    xSql = xSql & "     ,[標準個別区分]      = ? "
    xSql = xSql & "     ,[結合リリース日]    = ? "
    xSql = xSql & "     ,[テストリリース日]  = ? "
    xSql = xSql & "     ,[デモリリース日]    = ? "
    xSql = xSql & "     ,[本番リリース日]    = ? "
    xSql = xSql & "WHERE [案件NO]            = ? "
    xSql = xSql & "  AND [リリースフェーズ]  = ? "    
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
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,10)                      '案件No              , varchar(10)    
    Call xParameterList.addNumeric(aplngReleasePhase_Layer, 1, 0)               'リリースフェーズ    , numeric(1, 0)  
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update.asp)")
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
      
    afUpdateTable = True
   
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
        '"更新が終了しました。"
        xMessage = MSG_INF003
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
}
<%
End Sub
%>
