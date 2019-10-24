<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf020/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngTenpoCd        = apRequestDataMap.GetLng("lngTenpoCd", 0)
    apdateTargetDate    = apRequestDataMap.GetStr("dateTargetDate")
    aplngNebikiKingaku  = apRequestDataMap.GetLng("lngNebikiKingaku", 0)
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    apstrUpdateDate = cfSetDatetime()
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Select Case apstrSourceId
    Case "Update"
        Call csCollectOperationLog("更新(" & aplngTenpoCd & "," & apdateTargetDate & ")")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    Case "Delete"
        Call csCollectOperationLog("削除(" & aplngTenpoCd & "," & apdateTargetDate & ")")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    End Select
    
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    'トランザクション前処理
'    If Not afPreTransLogic() Then
'        Exit Sub
'    End If
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
    'トランザクション後処理
'    If Not afPostTransLogic() Then
'        Exit Sub
'    End If
    
End Sub


Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実績データを削除
    '--------------------------------------------------------
    If Not afDeleteTable() Then
        Exit Function
    End If
    
    If apstrSourceId = "Update" Then
        If aplngNebikiKingaku > 0 Then
            '--------------------------------------------------------
            ' 値引き金額用のレコードを登録
            '--------------------------------------------------------
            If Not afInsertNebinkiKingaku() Then
                Exit Function
            End If
        End If
        
        '--------------------------------------------------------
        ' 実績データを登録
        '--------------------------------------------------------
        If Not afInsertTable() Then
            Exit Function
        End If
    End If
    
    afMainTransLogic = True
    
End Function


Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : 実績データを削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTable = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_日別生産実績F] "
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTable = True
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

Function afInsertNebinkiKingaku()
'************************************************************************
'*  関数名      : Function afInsertNebinkiKingaku
'*  機能概要    : 値引き金額用のレコードを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertNebinkiKingaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_日別生産実績F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[合計数量]"
    xSql = xSql & ",[売価金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES "
    xSql = xSql & "(?"      '<企業CD, numeric(8,0),>
    xSql = xSql & ",?"      '<店舗CD, numeric(4,0),>
    xSql = xSql & ",?"      '<年月日, varchar(10),>
    xSql = xSql & ",'0'"    '<ﾒﾆｭｰCD, varchar(20),>
    xSql = xSql & ",''"     '<持込み食材CD, varchar(20),>
    xSql = xSql & ",0"      '<店内生産数, numeric(5,0),>
    xSql = xSql & ",0"      '<合計数量, numeric(5,0),>
    xSql = xSql & ",?"      '<売価金額, numeric(13,0),>
    xSql = xSql & ",0"      '<原価金額, numeric(13,0),>
    xSql = xSql & ",?"      '<ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"      '<更新日付, varchar(19),>
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    Call xParameterList.AddNumeric(aplngNebikiKingaku * -1, 13, 0)   '売価金額, numeric(13, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '更新日付, varchar(19)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertNebinkiKingaku(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertNebinkiKingaku = True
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

Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実績データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTable = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_日別生産実績F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[合計数量]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ",[売価金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[合計数量]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ",[売価金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '更新日付, varchar(19)
    xSql = xSql & " FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND ([持込み数] > 0 OR [店内生産数] > 0 OR [持出し数] > 0)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertTable = True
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


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Select Case apstrSourceId
        Case "Update"
            '"更新が終了しました。"
            xMessage = MSG_INF003
        Case "Delete"
            '"削除が終了しました。"
            xMessage = MSG_INF002
        End Select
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
