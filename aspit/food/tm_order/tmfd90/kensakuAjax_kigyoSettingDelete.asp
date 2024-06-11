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
'*  ファイル名  : kensakuAjax_kigyoSettingDelete.asp
'*  機能概要    : 取引設定情報削除処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）by 村山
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
    apstrWorkCreateDate                 = apRequestDataMap.GetStr("strKigyoSettingWorkCreateDate")
    aplngSelectedKigyoCode              = apRequestDataMap.GetStr("lngSelectedKigyoCode")
    aplngExistsSelectedKigyoSetting     = apRequestDataMap.Getlng("lngExistsSelectedKigyoSetting", P_CON_KIGYO_SETTING_UPDATE)
    apblnEigyoshoInfoTempUpdateFlg      = apRequestDataMap.GetBool("lngEigyoshoInfoTempUpdateFlg")
    apblnEigyoshoTempUpdateFlg          = apRequestDataMap.GetBool("lngEigyoshoTempUpdateFlg")

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("取引設定削除")
    
    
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）by 村山
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' M_取引設定の削除
    '--------------------------------------------------------
    IF NOT afDeleteTorihikiSrtting() THEN
        Exit Function
    END IF

    '--------------------------------------------------------
    ' M_取引設定_営業所情報の削除
    '--------------------------------------------------------
    If Not afDeleteTorihikiSrttingEigyosho() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' M_FTP出荷ﾃﾞｰﾀ営業所設定の削除
    '--------------------------------------------------------
    If Not afDeleteFTPEigyosho() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' M_仕入先自社管理コードの削除
    '--------------------------------------------------------
    If Not afDeleteJishaKanriCode() Then
        Exit Function
    End If

    If Not afSelectJishaKanriCodeSettingCount() Then
        Exit Function
    End If

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afDeleteTorihikiSrtting()
'************************************************************************
'*  関数名      : Function afDeleteTorihikiSrtting
'*  機能概要    : M_取引設定の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTorihikiSrtting = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM M_取引設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)                     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)                     '仕入先CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTorihikiSrtting(kensakuAjax_kigyoSettingDelete.asp)")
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
    
    afDeleteTorihikiSrtting = True
    
End Function

Function afDeleteTorihikiSrttingEigyosho()
'************************************************************************
'*  関数名      : Function afDeleteTorihikiSrttingEigyosho
'*  機能概要    : M_取引設定_営業所情報の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTorihikiSrttingEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_取引設定_営業所情報 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTorihikiSrttingEigyosho(kensakuAjax_kigyoSettingDelete.asp)")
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
    
    afDeleteTorihikiSrttingEigyosho = True
    
End Function

Function afDeleteFTPEigyosho()
'************************************************************************
'*  関数名      : Function afDeleteFTPEigyosho
'*  機能概要    : M_FTP出荷ﾃﾞｰﾀ営業所設定の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteFTPEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_FTP出荷ﾃﾞｰﾀ更新営業所設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteFTPEigyosho(kensakuAjax_kigyoSettingDelete.asp)")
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
    
    afDeleteFTPEigyosho = True
    
End Function

Function afDeleteJishaKanriCode()
'************************************************************************
'*  関数名      : Function afDeleteJishaKanriCode
'*  機能概要    : M_仕入先自社管理コード設定の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    
    afDeleteJishaKanriCode = False

    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [M_仕入先自社管理コード] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteJishaKanriCode(kensakuAjax_kigyoSettingDelete.asp):削除対象レコードの削除", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afDeleteJishaKanriCode = True
    
End Function

Function afSelectJishaKanriCodeSettingCount()
'************************************************************************
'*  関数名      : Function afSelectJishaKanriCodeSettingCount
'*  機能概要    : 自社管理コードダウンロード可否判断用件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afSelectJishaKanriCodeSettingCount = False

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT COUNT(*) AS [件数] "
    xSql = xSql & "FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintJishaKanriCodeRecordCount, "afSelectJishaKanriCodeSettingCount(kensakuAjax_kigyoSettingDelete.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintJishaKanriCodeRecordCount = CLng(apintJishaKanriCodeRecordCount) 
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afSelectJishaKanriCodeSettingCount = True
    
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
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
,"lngJishaKanriCodeCount" : <% cwStr(apintJishaKanriCodeRecordCount) %>
}
<%
End Sub
%>
