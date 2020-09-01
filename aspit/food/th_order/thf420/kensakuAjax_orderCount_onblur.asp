<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_orderCount_onblur
'*  機能概要    : 発注数onblur時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "START")
    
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
    agstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate             = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateDisplayPeriodCoveredFrom  = apRequestDataMap.GetStr("dateDisplayPeriodCoveredFrom")   '表示対象期間(From)
    apdateDisplayPeriodCoveredTo    = apRequestDataMap.GetStr("hidDisplayPeriodCoveredTo")      '表示対象期間(To)

    aplngResultCode = G_CON_RESULT_CODE_NG
    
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

    Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
     Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "asAjaxMain")
   
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
     Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "afMainTransLogic")
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateWorkTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateWorkTable()
'************************************************************************
'*  関数名      : Function afUpdateWorkTable
'*  機能概要    : ワークテーブルを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "afUpdateWorkTable")
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDBResult

    Dim xStoreCode                  '店舗CD
    Dim xDepartmentCode             '部門CD
    Dim xIngredientsCode            '食材CD

    Dim xOrderCountIndex            '更新する発注数のインデックス
    Dim xOrderCountColumnName       '更新する発注数の列名
    Dim xDisplayPeriodCoveredToIndex'表示対象期間(To)のインデックス
    Dim xTheoryStockCountColumnName '更新する理論在庫数の列名

    Dim xIdx                        'インデックス(ループ用)

    afUpdateWorkTable = False
    
    Set xParameterList = New ParameterList

    xStoreCode = apRequestDataMap.GetStr("StoreCode")               '店舗CD
    xDepartmentCode = apRequestDataMap.GetStr("DepartmentCode")     '部門CD
    xIngredientsCode = apRequestDataMap.GetStr("IngredientsCode")   '食材CD
    xOrderCountIndex = apRequestDataMap.GetStr("OrderCountIndex")   '更新する発注数のインデックス

    '入力されたセルの発注数(表示区分=7)を更新＆更新フラグを立てる
    xOrderCountColumnName = "発注量" & xOrderCountIndex             '更新する発注数の列名

    xSql = ""
    xSql = xSql & "UPDATE WH_物流センター用発注入力  "
    xSql = xSql & "SET "
    xSql = xSql & "    " & xOrderCountColumnName & " = ? "
    xSql = xSql & "    , [更新ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [表示区分] = 7 "

    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("OrderCount", 0), 8, 0)  '発注数
    Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                         '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                           'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("KigyoCode", 0), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(xStoreCode, 4, 0)                                '店舗CD
    Call xParameterList.AddNumeric(xDepartmentCode, 4, 0)                           '部門CD
    Call xParameterList.AddVarchar(xIngredientsCode, 13)                            '食材CD

	Call csSQLMonitorLog("kensakuAjax_orderCount_onblur.asp", "  afUpdateWorkTable:1",xSql,xParameterList)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable(kensakuAjax_orderCount_onblur:1)")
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

    'パラメータをクリア
    xParameterList.Clear()

    '入力されたセル以降(表示対象期間(To)まで)の理論在庫数(表示区分=6)を更新
    xDisplayPeriodCoveredToIndex = DateDiff("d",apdateDisplayPeriodCoveredFrom,apdateDisplayPeriodCoveredTo)    '表示対象期間(To)のインデックスを求める
    For xIdx = xOrderCountIndex To xDisplayPeriodCoveredToIndex
        If Len(xTheoryStockCountColumnName ) Then
            xTheoryStockCountColumnName = xTheoryStockCountColumnName & " , "
        End If
        xTheoryStockCountColumnName = xTheoryStockCountColumnName & "発注量" & xIdx & " = 発注量" & xIdx & " + ? "  '現在の理論在庫数に発注数(入力前後の差)を足す
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("OrderCountDifference", 0), 8, 0)  '発注数(入力前後の差)
    Next

    xSql = ""
    xSql = xSql & "UPDATE WH_物流センター用発注入力  "
    xSql = xSql & "SET "
    xSql = xSql & "    " & xTheoryStockCountColumnName
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [表示区分] = 6 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                         '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                           'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("KigyoCode", 0), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(xStoreCode, 4, 0)                                '店舗CD
    Call xParameterList.AddNumeric(xDepartmentCode, 4, 0)                           '部門CD
    Call xParameterList.AddVarchar(xIngredientsCode, 13)                            '食材CD

	Call csSQLMonitorLog("kensakuAjax_orderCount_onblur.asp", "  afUpdateWorkTable:2",xSql,xParameterList)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable(kensakuAjax_orderCount_onblur:2)")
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
    
    Set xParameterList = Nothing
        
    afUpdateWorkTable = True
    
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
     Call csMonitorLog("kensakuAjax_orderCount_onblur.asp", "asCreateJSON_MeisaiUpdate")
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '正常終了時は何も表示しない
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
}
<%
End Sub
%>
