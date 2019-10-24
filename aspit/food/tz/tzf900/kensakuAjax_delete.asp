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
'*  ファイル名  : kensakuAjax_delete.asp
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
    aplngCurrentPage                    = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou                     = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber                      = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")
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
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
        
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afPreTransLogic = False
     
    '--------------------------------------------------------
    ' 変更チェック
    '--------------------------------------------------------  
    Set xDBResult = afExistsAnkenKanriMaster()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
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
      
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    afMainTransLogic = False
       
    '--------------------------------------------------------
    ' 実テーブルの削除
    '--------------------------------------------------------
    If Not afDelete_KanriAnkenMasterTable() Then
        Exit Function
    End If

    If Not afDelete_KanriAnkenObjMasterTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afDelete_KanriAnkenMasterTable()
'************************************************************************
'*  関数名      : Function afDelete_KanriAnkenMasterTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDelete_KanriAnkenMasterTable = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM [管理_案件マスタ] "
    xSql = xSql & "WHERE [案件NO]             = ? "
    xSql = xSql & "  AND [リリースフェーズ]   = ? "
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,10)                      '案件No              , varchar(10)  
    Call xParameterList.addNumeric(aplngReleasePhase_Layer, 1, 0)               'リリースフェーズ    , numeric(1, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_KanriAnkenMasterTable(kensakuAjax_delete.asp)")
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
    afDelete_KanriAnkenMasterTable = True
    
End Function

Function afDelete_KanriAnkenObjMasterTable()
'************************************************************************
'*  関数名      : Function afDelete_KanriAnkenObjMasterTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDelete_KanriAnkenObjMasterTable = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM [管理_案件オブジェクトマスタ] "
    xSql = xSql & "WHERE [案件NO]             = ? "
    xSql = xSql & "  AND [リリースフェーズ]   = ? "
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,10)                      '案件No              , varchar(10)  
    Call xParameterList.addNumeric(aplngReleasePhase_Layer, 1, 0)               'リリースフェーズ    , numeric(1, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_KanriAnkenObjMasterTable(kensakuAjax_delete.asp)")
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
    afDelete_KanriAnkenObjMasterTable = True
    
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
        '"削除が終了しました。"
        xMessage = MSG_INF002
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
}
<%
End Sub
%>
