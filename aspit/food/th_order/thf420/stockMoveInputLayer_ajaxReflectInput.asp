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
'*  ファイル名  : stockMoveInputLayer_ajaxReflectInput.asp
'*  機能概要    : 在庫移動入力更新後のメイン画面反映のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "START")
   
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
    apdateDisplayPeriodCoveredFrom      = apRequestDataMap.GetStr("dateDisplayPeriodCoveredFrom")   '表示対象期間(From)
    apdateDisplayPeriodCoveredTo        = apRequestDataMap.GetStr("hidDisplayPeriodCoveredTo")      '表示対象期間(To)
    apdateReferenceDate                 = apRequestDataMap.GetStr("dateReferenceDate")              '基準日
    apstrWorkCreateDate                 = apRequestDataMap.GetStr("strWorkCreateDate")              'ワーク作成日時

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '表示対象期間の日数
    apDisplayPeriodCoveredDayCount = DateDiff("d", apdateDisplayPeriodCoveredFrom, apdateDisplayPeriodCoveredTo)

    'サーバー名を取得
    apServerName = cfGetServerName()

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxMain()
        
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If

    'DB接続解除
    Call cfCloseDatabase

    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "asAjaxMain")
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

End Sub

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "afGetWorkDataList")
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Dim xLogisticsCenterCode            '物流センターCD
    Dim xIngredientsCode                '企業食材CD
    xLogisticsCenterCode            = apRequestDataMap.GetStr("LogisticsCenterCode")
    xIngredientsCode                = apRequestDataMap.GetStr("IngredientsCode")
    
    afGetWorkDataList = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      *  "
    xSql = xSql & "FROM "
    xSql = xSql & "    (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              [発注量0] "
    xSql = xSql & "            , [発注量1] "
    xSql = xSql & "            , [発注量2] "
    xSql = xSql & "            , [発注量3] "
    xSql = xSql & "            , [発注量4] "
    xSql = xSql & "            , [発注量5] "
    xSql = xSql & "            , [発注量6] "
    xSql = xSql & "            , [発注量7] "
    xSql = xSql & "            , [発注量8] "
    xSql = xSql & "            , [発注量9] "
    xSql = xSql & "            , [発注量10] "
    xSql = xSql & "            , [発注量11] "
    xSql = xSql & "            , [発注量12] "
    xSql = xSql & "            , [発注量13] "
    xSql = xSql & "            , [発注量14] "
    xSql = xSql & "            , [発注量15] "
    xSql = xSql & "            , [発注量16] "
    xSql = xSql & "            , [発注量17] "
    xSql = xSql & "            , [発注量18] "
    xSql = xSql & "            , [発注量19] "
    xSql = xSql & "            , [発注量20] "
    xSql = xSql & "            , [発注量21] "
    xSql = xSql & "            , [発注量22] "
    xSql = xSql & "            , [発注量23] "
    xSql = xSql & "            , [発注量24] "
    xSql = xSql & "            , [発注量25] "
    xSql = xSql & "            , [発注量26] "
    xSql = xSql & "            , [発注量27] "
    xSql = xSql & "            , ROW_NUMBER() OVER (ORDER BY [食材CD], [仕入先CD], [大分類CD]) AS 行番号  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            WH_物流センター用発注入力  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            SESSIONID = ? "
    xSql = xSql & "            AND [作成日時] = ? "
    xSql = xSql & "            AND [サーバー名] = ? "
    xSql = xSql & "            AND [表示区分] = ? "
    xSql = xSql & "            AND [物流ｾﾝﾀｰCD] = ? "
    xSql = xSql & "            AND [食材CD] = ? "
    xSql = xSql & "    ) TEMP  "

    Call xParameterList.AddVarchar(Session.SessionID, 20)                               'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                             '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)                                    'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("DisplayDivision"), 1, 0)    '表示区分
    Call xParameterList.AddNumeric(xLogisticsCenterCode, 4, 0)                          '物流ｾﾝﾀｰCD
    Call xParameterList.AddVarchar(xIngredientsCode,13)                                 '企業食材CD

    Call csSQLMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "  afGetWorkDataList:1",xSql,xParameterList)
    Set apMeisaiDBResult_TheoryStockCount = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList:1(stockMoveInputLayer_ajaxReflectInput.asp)")
    Select Case apMeisaiDBResult_TheoryStockCount.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_DATA_NONE,SQL_NG
        If apMeisaiDBResult_TheoryStockCount.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    If CLng(apRequestDataMap.GetStr("DisplayDivision")) = 6 Then
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      [発注勧告数] "
        xSql = xSql & "FROM "
        xSql = xSql & "    WH_物流センター用発注入力  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    SESSIONID = ? "
        xSql = xSql & "    AND [作成日時] = ? "
        xSql = xSql & "    AND [サーバー名] = ? "
        xSql = xSql & "    AND [表示区分] = 7 "
        xSql = xSql & "    AND [物流ｾﾝﾀｰCD] = ? "
        xSql = xSql & "    AND [食材CD] = ? "

        Call xParameterList.AddVarchar(Session.SessionID, 20)                               'SESSIONID
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                             '作成日時
        Call xParameterList.AddVarchar(apServerName, 20)                                    'サーバー名
        Call xParameterList.AddNumeric(xLogisticsCenterCode, 4, 0)                          '物流ｾﾝﾀｰCD
        Call xParameterList.AddVarchar(xIngredientsCode,13)                                 '企業食材CD

        Call csSQLMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "  afGetWorkDataList:2",xSql,xParameterList)
        Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList:2(stockMoveInputLayer_ajaxReflectInput.asp)")
        Select Case apMeisaiDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_DATA_NONE,SQL_NG
            If apMeisaiDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select
    End If

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "asCreateHtml_MeisaiSearch")
    const IDX_ORDERCOUNT_START = 0
    Dim xAddDays
    Dim xIdx
    Dim xClassRowColor                      '背景色用クラス
    Dim xClassRowColor_OrderRecommendation  '発注勧告の背景色用クラス

    xIdx=apRequestDataMap.GetStr("Idx_Y")

    '背景色の設定
    If xIdx Mod 2 = 1 Then
        '偶数行の場合、偶数用背景色(水色)を設定
        xClassRowColor = "cell_field"
    Else
        '奇数行の場合、奇数用背景色(白)を設定
        xClassRowColor = "cell_field_odd"
    End If

    Select Case apRequestDataMap.GetStr("DisplayDivision")
    Case 2
        '入荷数
        For xAddDays = 0 To apDisplayPeriodCoveredDayCount%>
            <td class="<%cwStr(xClassRowColor & xClassRowColor_OrderRecommendation)%> cell_right">
                <span id="idReceiveCount_X<%cwStr(cfZeroFmt(xAddDays,2))%>_Y<%cwStr(cfZeroFmt(xIdx,2))%>"><% cwStr(apMeisaiDBResult_TheoryStockCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, 0)) %></span>
            </td>
    <%  Next
    Case 6
        '理論在庫数
        For xAddDays = 0 To apDisplayPeriodCoveredDayCount
            '理論在庫数の背景色を設定
            Call asSetColor_TheoryStockCount(IDX_ORDERCOUNT_START + xAddDays,0,xAddDays,0,xClassRowColor_OrderRecommendation)%>
            <td class="<%cwStr(xClassRowColor & xClassRowColor_OrderRecommendation)%> cell_right">
                <span id="idTheoryStockCount_X<%cwStr(cfZeroFmt(xAddDays,2))%>_Y<%cwStr(cfZeroFmt(xIdx,2))%>"><% cwStr(apMeisaiDBResult_TheoryStockCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, 0)) %></span>
            </td>
    <%  Next
    End Select
%>
    <input type="hidden" id="hidReflectStockMoveInput_SubResult" value="0" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxReflectInput.asp", "asCreateHtml_MeisaiSearch_Error")
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidReflectStockMoveInput_SubResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
