<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisaiAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 21.11.18 No.215 スマレジとの売上連携対応（s-1091） by 鈴木
'*              : Rev 25.9.17  V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
    
    Dim aglngKigyoCD
    Dim aglngTenpoCD
    Dim agstrUriagebi
    Dim agstrReceiptNo
    Dim agstrKaikeiDate
    Dim agstrRegisterNo
    Dim agstrReason
    Dim agSelTenpo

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
    aglngKigyoCD                = apRequestDataMap.GetLng("hidKigyoCD_Second", 0)
    aglngTenpoCD                = apRequestDataMap.GetLng("hidTenpoCD_Second", 0)
    agstrUriagebi               = apRequestDataMap.GetStr("hidUriagebi_Second")
    agstrReceiptNo              = apRequestDataMap.GetStr("hidReceiptNo_Second")
    agstrKaikeiDate             = apRequestDataMap.GetStr("hidKaikeiDate_Second")
    agstrRegisterNo             = apRequestDataMap.GetStr("hidRegisterNo_Second")
    agstrReason                 = apRequestDataMap.GetStr("idTextAreaReason")
    agSelTenpo                  = apRequestDataMap.GetLng("hidSelTenpo_Second", 0)
    apdateUpdateDateFrom        = apRequestDataMap.GetStr("hidDateFrom_Second")
    apdateUpdateDateTo          = apRequestDataMap.GetStr("hidDateTo_Second")
    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細更新")
    
    aplngFcMode = Right(SESSION("PROCID"),1)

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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xSqlUpdate
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTable = False

    Set xParameterList = New ParameterList
    xSqlUpdate = "    UPDATE A_取消レシートHF "
    xSql = afCreateUpdateTable("A_取消レシートHF")
    Call xParameterList.AddVarchar(agstrReason, 200) '理由
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfFormatDateTime(Now), 19) 'システム日付
    Call xParameterList.AddNumeric(aglngKigyoCD, 8, 0) '企業CD
    Call xParameterList.AddNumeric(aglngTenpoCD, 4, 0) '店舗CD
    Call xParameterList.AddVarchar(agstrUriagebi, 19) '売上日
    Call xParameterList.AddVarchar(agstrReceiptNo, 21) 'レシートNo
    Call xParameterList.AddVarchar(agstrKaikeiDate, 19) '会計日時
    Call xParameterList.AddVarchar(agstrRegisterNo, 13) 'レジNo

    'SQL発行
    Set xDBResult = cfExecuteSql(xSqlUpdate & xSql, xParameterList, "afUpdateTable(meisaiAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '更新件数が0の場合、BKに更新
        If xDBResult.RecordCnt = 0 Then
            xSqlUpdate = "    UPDATE BK_A_取消レシートHF "
            xSql = afCreateUpdateTable("BK_A_取消レシートHF")
            'SQL発行
            Set xDBResult = cfExecuteSql(xSqlUpdate & xSql, xParameterList, "afUpdateTable(meisaiAjax_update.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                'BKも更新件数が0の場合、エラー
                If xDBResult.RecordCnt = 0 Then
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    Set xParameterList = Nothing
                    Exit Function
                End If
            Case Else
                'SQL_NG
                aplngResultCode = G_CON_RESULT_CODE_NG
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    Case Else
        'SQL_NG
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afUpdateTable = True
    
End Function

Function afCreateUpdateTable(vTable)
'************************************************************************
'*  関数名      : Function afCreateUpdateTable
'*  機能概要    : Update文の作成
'*  引数        : 無し
'*  戻り値      : Update文
'*  備考        :
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xSql

    xSql = " SET"
    xSql = xSql & "   理由 = ?"
    xSql = xSql & "   , ﾕｰｻﾞID = ?"
    xSql = xSql & "   , 更新日付 = ?"
    xSql = xSql & " WHERE "
    xSql = xSql & vTable & ".企業CD = ?"
    xSql = xSql & "  AND " & vTable & ".店舗CD = ?"
    xSql = xSql & "  AND " & vTable & ".売上日 = ?"
    xSql = xSql & "  AND " & vTable & ".ﾚｼｰﾄNo = ?"
    xSql = xSql & "  AND " & vTable & ".会計日時 = ?"
    xSql = xSql & "  AND " & vTable & ".ﾚｼﾞNo = ?"

    afCreateUpdateTable = xSql
    
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage ="更新しました。"
    Case Else
        xMessage = "更新に失敗しました。"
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
