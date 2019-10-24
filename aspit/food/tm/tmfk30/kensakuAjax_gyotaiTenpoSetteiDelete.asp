<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_gyotaiTenpoSetteiDelete.asp
'*  機能概要    : 業態or店舗設定データ削除処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
Dim xIdx_J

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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngGyotaiCode      = apRequestDataMap.GetLng("lngGyotaiCode", 0) 
    aplngTenpoCode       = apRequestDataMap.GetLng("lngTenpoCode", 0)
    aplngSetteiTani      = apRequestDataMap.GetLng("lngSetteiTani", 0)
    For xIdx_J = 0 To 8
        aplngJikantaiFlag_Old(xIdx_J) = apRequestDataMap.GetLng("hidJikantaiFlag_GyoutaiTenpo_Old_"& xIdx_J, 0)
    Next
    
    aplngResultCode      = G_CON_RESULT_CODE_NG

    Call csCollectOperationLog("業態or店舗設定データ削除")
    
    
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
    Call asCreateJSON_GyotaiTenpoSetteiUpdate()
    Set apRequestDataMap = Nothing
    

Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 削除対象の店舗設定データで使用可能となっている各時間帯が、業態設定でも使用可能かチェック
    '--------------------------------------------------------
    If Not afCheckDeleteData() Then
        Exit Function
    End If
        
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' M_生産時間帯の削除
    '--------------------------------------------------------
    If Not afDeleteTable() Then
        Exit Function
    End If
    
    
    afMainTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afPostTransLogic = False
    

    
    afPostTransLogic = True
    
End Function


Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : M_生産時間帯の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteTable = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "DELETE FROM M_生産時間帯 "
    xSql = xSql & "WHERE 企業CD = ? "                                   
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    If aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI Then
        xSql = xSql & "  AND 業態CD = ? "                            
        xSql = xSql & "  AND 店舗CD = 0 "                            
        Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)        '業態CD, numeric(4, 0)
    Else                           
        xSql = xSql & "  AND 業態CD = 0 "   
        xSql = xSql & "  AND 店舗CD = ? "                            
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)         '店舗CD, numeric(4, 0)
    End If

	'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable(kensakuAjax_gyotaiTenpoSetteiDelete.asp)")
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
    
    afDeleteTable = True
    
End Function


Function afCheckDeleteData()
'************************************************************************
'*  関数名      : Function afCheckDeleteData
'*  機能概要    : 削除対象の店舗設定データで使用可能となっている各時間帯が、業態設定でも使用可能かチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 店舗設定データを削除時のみ
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xSqlDeleteJikantai

    afCheckDeleteData = False

    If aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI Then
        '業態設定削除時はチェックなし
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        afCheckDeleteData = True
        Exit Function
    End If

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " 時間帯1使用有無"
    For xIdx = 1 To 8
        xSql = xSql & ",時間帯" & xIdx +1 & "使用有無"
    Next
    xSql = xSql & " FROM M_生産時間帯 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ? "               
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                   '企業CD, numeric(8, 0)
    xSql = xSql & "   AND 業態CD =  "                               
    xSql = xSql & "       (SELECT 業態CD FROM M_店舗 WITH(NOLOCK)"
    xSql = xSql & "        WHERE 企業CD = ? "
    xSql = xSql & "          AND 店舗CD = ? )"                                   
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                   '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)                      '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckDeleteData(kensakuAjax_gyotaiTenpoSetteiDelete.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        '削除対象店舗データ=使用有　かつ　業態データ=使用無　をチェック
        For xIdx = 0 To 8
            If aplngJikantaiFlag_Old(xIdx) = 1 And Clng(xDBResult.RecordTbl(xIdx , 0)) = 0 Then
                '追加メッセージ表示
                aplngResultCode = P_CON_RESULT_CODE_SUCCESSFUL_NOGYOTAIDATA
                Exit For
            End If
        Next
    Case SQL_DATA_NONE
        '業態設定データがない場合は、チェックなし
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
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

    afCheckDeleteData = True
    
End Function

Sub asCreateJSON_GyotaiTenpoSetteiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_GyotaiTenpoSetteiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMessage
    xMessage = ""

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"削除が終了しました。"
        xMessage = MSG_INF002
    Case P_CON_RESULT_CODE_SUCCESSFUL_NOGYOTAIDATA
        '"削除が終了しました。"
        xMessage = MSG_INF002
        xMessage = xMessage & "<br><br>※次回より参照する業態設定の時間帯では使用不可となっている時間帯が存在するため "
        xMessage = xMessage & "<br>各入力画面や帳票には正しく表示されません。ご注意ください。"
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
