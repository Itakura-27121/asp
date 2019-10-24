<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf750/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_delete.asp
'*  機能概要    : 削除処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngRegistMode             = apRequestDataMap.GetLng("lngRegistMode", 9)
    aplngHaikiKubun_Regist      = apRequestDataMap.GetLng("lngHaikiKubun_Regist", P_CON_HAIKIKUBUN_MENU)
    apstrHaikiRiyuuCode_Regist  = apRequestDataMap.GetStrNullToDefault("strHaikiRiyuuCode_Regist", "")
    apstrHaikiRiyuuName_Regist  = apRequestDataMap.GetStrNullToDefault("strHaikiRiyuuName_Regist", "")
    aplngSyokiHyojiFlag_Regist  = apRequestDataMap.GetLng("lngSyokihyojiFlag_Regist", 0)

    aplngHaikiKubun             = apRequestDataMap.GetLng("lngHaikiKubun_RegistLayer", P_CON_HAIKIKUBUN_ALL)
    apstrHaikiRiyuuCodeFrom     = apRequestDataMap.GetStr("strHaikiRiyuuCodeFrom_RegistLayer")
    apstrHaikiRiyuuCodeTo       = apRequestDataMap.GetStr("strHaikiRiyuuCodeTo_RegistLayer")
    aplngHaikiRiyuuCodeMethod   = apRequestDataMap.GetLng("lngHaikiRiyuuCodeMethod_RegistLayer", G_CON_SHITEI_METHOD_VALUE)
    apstrHaikiRiyuuName         = apRequestDataMap.GetStr("strHaikiRiyuuName_RegistLayer")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount_RegistLayer", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage_RegistLayer", 1)
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("データ削除")
    
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
    
    'トランザクション後処理
    If Not afPostTransLogic() Then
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
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************

Dim xDBResult   
     
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 削除対象データが存在するかチェック
    '--------------------------------------------------------
    Set xDBResult = afExistsHaikiRiyuuMaster()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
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
    
    '--------------------------------------------------------
    ' 削除対象のマスタに実績データが存在するかチェック
    '--------------------------------------------------------
    Set xDBResult = afExistsJissekiData()
    Select Case xDBResult.Code
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        aplngResultCode = P_CON_RESULT_CODE_JISSEKIARI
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


    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    afMainTransLogic = False
   
    '--------------------------------------------------------
    ' 実テーブルへの削除
    '--------------------------------------------------------
    If Not afDeleteTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    afPostTransLogic = False
    
    '何か処理あれば
    If False Then
        'エラー時は必要に応じてaplngResultCodeにエラーコードを設定すること
        Exit Function
    End If
    
    afPostTransLogic = True
    
End Function


Function afExistsJissekiData()
'************************************************************************
'*  関数名      : Function afExistsJissekiData
'*  機能概要    : 削除対象のマスタに実績データが存在するかチェック
'*  引数        : なし
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList

    'SQL文
    If aplngHaikiKubun_Regist = P_CON_HAIKIKUBUN_MENU Then
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " TOP 1 [企業CD]"
        xSql = xSql & " FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD]     = ?"
        xSql = xSql & "   AND [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分]   = 0"
        xSql = xSql & "   AND [G_ﾒﾆｭｰ廃棄F].[廃棄理由CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD    , numeric(8, 0)
        Call xParameterList.AddNumeric(apstrHaikiRiyuuCode_Regist, 2, 0)         '廃棄理由CD, numeric(2, 0)
    Else
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " TOP 1 [企業CD]"
        xSql = xSql & " FROM [G_食材廃棄F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_食材廃棄F].[企業CD]     = ?"
        xSql = xSql & "   AND [G_食材廃棄F].[ﾒﾆｭｰ区分]   > 0"
        xSql = xSql & "   AND [G_食材廃棄F].[廃棄理由CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD    , numeric(8, 0)
        Call xParameterList.AddNumeric(apstrHaikiRiyuuCode_Regist, 2, 0)         '廃棄理由CD, numeric(2, 0)
    End If

    Set afExistsJissekiData = cfIsExistData(xSql, xParameterList, "afExistsJissekiData(kensakuAjax_delete.asp)")
    Set xParameterList = Nothing
    
End Function


Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : 実テーブルへの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteTable = False

    Set xParameterList = New ParameterList


    xSql = ""
    xSql = xSql & "DELETE FROM [M_廃棄理由] "
    xSql = xSql & "WHERE [企業CD]       = ? "
    xSql = xSql & "  AND [廃棄区分]     = ? "
    xSql = xSql & "  AND [廃棄理由CD]   = ? "  
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD    , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngHaikiKubun_Regist, 1, 0)        '廃棄区分  , numeric(1, 0)
    Call xParameterList.AddNumeric(apstrHaikiRiyuuCode_Regist, 2, 0)    '廃棄理由CD, numeric(2, 0)


    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable(kensakuAjax_delete.asp)")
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

    afDeleteTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"削除が終了しました。"
        xMessage = MSG_INF002
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"廃棄理由コード「{1}」は他のユーザによりデータが削除されています。"
        xMessage = Replace(Replace(MSG_ERR043, "{0}", "廃棄理由"), "{1}", apstrHaikiRiyuuCode_Regist)
    Case P_CON_RESULT_CODE_JISSEKIARI
        xMessage = "廃棄理由コード「" & apstrHaikiRiyuuCode_Regist & "」は、実績データが存在するため削除できません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
, "lngHaikiKubun_RegistLayer"                    : "<% cwStr(aplngHaikiKubun) %>"
, "strHaikiRiyuuCodeFrom_RegistLayer"            : "<% cwStr(apstrHaikiRiyuuCodeFrom) %>"
, "strHaikiRiyuuCodeTo_RegistLayer"              : "<% cwStr(apstrHaikiRiyuuCodeTo) %>"
, "lngHaikiRiyuuCodeMethod_RegistLayer"          : "<% cwStr(aplngHaikiRiyuuCodeMethod) %>"
, "strHaikiRiyuuName_RegistLayer"                : "<% cwStr(apstrHaikiRiyuuName) %>"
, "lngDisplayCount_RegistLayer"                  : "<% cwStr(aplngDisplayCount) %>"
, "lngCurrentPage_RegistLayer"                   : "<% cwStr(aplngCurrentPage) %>"
}
<%
End Sub
%>
