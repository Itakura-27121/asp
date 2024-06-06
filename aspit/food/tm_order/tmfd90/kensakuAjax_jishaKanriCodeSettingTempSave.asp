<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_jishaKanriCodeSettingTempSave.asp
'*  機能概要    : 自社管理コード設定の一時保存時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim apstrLogName
    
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
    apstrLogName = SESSION("PROCID")
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate_jishaKanri")

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("自社管理コード設定の一時保存")
    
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
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    objConn.BeginTrans 'トランザクション開始

    '一時保存データ事前削除
    If Not afDeleteWorkData() Then
        objConn.RollbackTrans 'ロールバック
        Call cfCloseDatabase
        Exit Sub
    End If
    
    '表示されている画面のワークを更新
    If Not afUpdateWork_Input() Then
        objConn.RollbackTrans 'ロールバック
        Call cfCloseDatabase
        Exit Sub
    End If
    If Not afUpdateWorkValidSetting() Then
        objConn.RollbackTrans 'ロールバック
        Call cfCloseDatabase
        Exit Sub
    End If

    objConn.CommitTrans 'コミット
    
End Sub

Function afDeleteWorkData()
'************************************************************************
'*  関数名      : Function afDeleteWorkData
'*  機能概要    : 一時保存ワークの事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 既存の一時保存レコードと被りがある場合は事前に削除しておく
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    
    afDeleteWorkData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "WHERE [一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "    AND EXISTS ( "
    xSql = xSql & "        SELECT * "
    xSql = xSql & "        FROM [WM_仕入先自社管理コード] AS [WK_明細] "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            [一時保存ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[作成日時] = [WK_明細].[作成日時] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[SESSIONID] = [WK_明細].[SESSIONID] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[サーバー名] = [WK_明細].[サーバー名] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[仕入先CD] = [WK_明細].[仕入先CD] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[企業CD] = [WK_明細].[企業CD] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[店舗CD] = [WK_明細].[店舗CD] "
    xSql = xSql & "            AND [WM_仕入先自社管理コード].[部門CD] = [WK_明細].[部門CD] "
    xSql = xSql & "    ) "

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteWorkData(kensakuAjax_jishaKanriCodeSettingTempSave.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afDeleteWorkData = True
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("hidRowCount_jishaKanri", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_jishaKanriCodeSettingTempSave.asp)", err.Description & ":レコード数=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 1 To xlngRecordCnt
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afUpdateWork_Input = True
    
End Function

Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行番号
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    Dim xJishaKanriCode
    
    afUpdateWork_Input_Sub = False

    xJishaKanriCode = apRequestDataMap.GetLng("idInputJishaKanriCode_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_仕入先自社管理コード] "
    xSql = xSql & "SET [自社管理CD] = ? "
    xSql = xSql & "   ,[一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "   ,[行番号] = 0 "
    Call xParameterList.AddNumeric(xJishaKanriCode, 8,0)          '自社管理CD, numeric(8, 0)
    xSql = xSql & "WHERE "
    xSql = xSql & "    [作成日時] = ? "
    xSql = xSql & "    AND [SESSIONID] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [仕入先CD] = ? "
    xSql = xSql & "    AND [一時保存ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "    AND [行番号] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vIdx, 3, 0)                    '行番号, numeric(3, 0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateWork_Input_Sub(kensakuAjax_jishaKanriCodeSettingTempSave.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_Input_Sub = True
    
End Function

Function afUpdateWorkValidSetting()
'************************************************************************
'*  関数名      : Function afUpdateWorkValidSetting
'*  機能概要    : 一時保存ワークレコードの有効設定区分を更新する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワークを考慮した自社管理CDの設定状況からこの時点の有効設定区分を割り出す
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    
    afUpdateWorkValidSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""

    xSql = xSql & "UPDATE [WM_仕入先自社管理コード] "
    xSql = xSql & "SET [有効設定区分] = [MAIN].[有効設定区分] "
    '▼サブクエリ [MAIN]の開始▼
    xSql = xSql & "FROM ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        [仕入先CD] "
    xSql = xSql & "        , [企業CD] "
    xSql = xSql & "        , [店舗CD] "
    xSql = xSql & "        , [部門CD] "
    xSql = xSql & "        , CASE [SUB].[設定単位区分] "
                              '企業レコードの判断
    xSql = xSql & "            WHEN 1 THEN 1 "
                              '店舗レコードの判断
    xSql = xSql & "            WHEN 2 THEN CASE WHEN [SUB].[自社管理CD] > 0 THEN 2 ELSE 1 END "
                              '部門レコードの判断
    xSql = xSql & "            WHEN 3 THEN CASE WHEN [SUB].[自社管理CD] > 0 THEN 3 "
    xSql = xSql & "                ELSE CASE WHEN EXISTS ( "
    xSql = xSql & "                        SELECT * "
    xSql = xSql & "                        FROM [WM_仕入先自社管理コード] AS [WK_店舗単位設定] "
    xSql = xSql & "                        WHERE [WK_店舗単位設定].[自社管理CD] > 0 "
    xSql = xSql & "                          AND [WK_店舗単位設定].[部門CD] = 0 "
    xSql = xSql & "                          AND [WK_店舗単位設定].[作成日時] = ? "
    xSql = xSql & "                          AND [WK_店舗単位設定].[SESSIONID] = ? "
    xSql = xSql & "                          AND [WK_店舗単位設定].[サーバー名] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)
    xSql = xSql & "                          AND [SUB].[仕入先CD] = [WK_店舗単位設定].[仕入先CD] "
    xSql = xSql & "                          AND [SUB].[企業CD] = [WK_店舗単位設定].[企業CD] "
    xSql = xSql & "                          AND [SUB].[店舗CD] = [WK_店舗単位設定].[店舗CD] "
    xSql = xSql & "                    ) THEN 2 ELSE 1 END END "
    xSql = xSql & "            END AS [有効設定区分] "
    '▼一時保存されたワーク + マスタ のUNION ▼
    xSql = xSql & "    FROM ( "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                [WM_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "                , [WM_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "                , [WM_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "                , [WM_仕入先自社管理コード].[部門CD] "
    xSql = xSql & "                , [WM_仕入先自社管理コード].[自社管理CD] "
    xSql = xSql & "                , [WM_仕入先自社管理コード].[設定単位区分] "
    xSql = xSql & "            FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "            WHERE [WM_仕入先自社管理コード].[作成日時] = ? "
    xSql = xSql & "                AND [WM_仕入先自社管理コード].[SESSIONID] = ? "
    xSql = xSql & "                AND [WM_仕入先自社管理コード].[サーバー名] = ? "
    xSql = xSql & "                AND [WM_仕入先自社管理コード].[仕入先CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '仕入先CD, numeric(8, 0)
    xSql = xSql & "                AND [一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "            UNION ALL "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                [M_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "                , [M_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "                , [M_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "                , [M_仕入先自社管理コード].[部門CD] "
    xSql = xSql & "                , [M_仕入先自社管理コード].[自社管理CD] "
    xSql = xSql & "                , CASE WHEN [M_仕入先自社管理コード].[部門CD] > 0 THEN 3 "
    xSql = xSql & "                  ELSE CASE WHEN [M_仕入先自社管理コード].[店舗CD] > 0 THEN 2 "
    xSql = xSql & "                  ELSE 1 END "
    xSql = xSql & "                  END AS [設定単位区分] "
    xSql = xSql & "            FROM "
    xSql = xSql & "                [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "            WHERE [M_仕入先自社管理コード].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '仕入先CD, numeric(8, 0)
    xSql = xSql & "              AND NOT EXISTS ( "
    xSql = xSql & "                  SELECT * "
    xSql = xSql & "                  FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "                  WHERE [WM_仕入先自社管理コード].[作成日時] = ? "
    xSql = xSql & "                    AND [WM_仕入先自社管理コード].[SESSIONID] = ? "
    xSql = xSql & "                    AND [WM_仕入先自社管理コード].[サーバー名] = ? "
    xSql = xSql & "                    AND [WM_仕入先自社管理コード].[一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "                    AND [M_仕入先自社管理コード].[仕入先CD] = [WM_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "                    AND [M_仕入先自社管理コード].[企業CD] = [WM_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "                    AND [M_仕入先自社管理コード].[店舗CD] = [WM_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "                    AND [M_仕入先自社管理コード].[部門CD] = [WM_仕入先自社管理コード].[部門CD] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)
    xSql = xSql & "             ) "
    xSql = xSql & "     ) AS [SUB] "
    '▲一時保存されたワーク + マスタ のUNION ▲

    xSql = xSql & " ) AS [MAIN] "
    '▲サブクエリ [MAIN]の終了▲

    xSql = xSql & "WHERE [WM_仕入先自社管理コード].[作成日時] = ? "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[SESSIONID] = ? "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[サーバー名] = ? "
    xSql = xSql & "  AND [一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[仕入先CD] = [MAIN].[仕入先CD] "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[企業CD] = [MAIN].[企業CD] "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[店舗CD] = [MAIN].[店舗CD] "
    xSql = xSql & "  AND [WM_仕入先自社管理コード].[部門CD] = [MAIN].[部門CD] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateWorkValidSetting(kensakuAjax_jishaKanriCodeSettingTempSave.asp)", apstrLogName, true)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWorkValidSetting = True
    
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"一時保存を行いました。"
        xMessage = "<p>一時保存を行いました。</p>" + "<p>閉じるボタン押下後の画面で「更新」を押下すると設定完了となります。</p>"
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
