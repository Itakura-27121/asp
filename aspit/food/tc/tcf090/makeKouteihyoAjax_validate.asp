<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_validate.asp
'*  機能概要    : コマンドボタン実行時の入力チェック処理（サーバ処理ありの入力チェック）
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")

    '作業開始時間
    apstrOperationStartDatetime = apRequestDataMap.GetStrNullToDefault("operationstartdatetime", "")

    '調理工程表情報
    apstrBaseKouteihyoId    = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")

    'メニュー情報
    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)    

    'コマンド部実行タイプ
    apstrSourceCommandName  = apRequestDataMap.GetStrNullToDefault("commandname", "")

    aplngResultCode = G_CON_RESULT_CODE_NG

    Call csCollectOperationLog("調理工程表：入力チェック")
    
    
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
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    '--------------------------------------------------------
    ' 他ユーザー更新チェック
    '--------------------------------------------------------
    If apstrSourceCommandName = "imgCmdCreate" Then
        'C_調理工程表への他ユーザー更新チェックは、作成完了時のみ
        If (Not afValidate_Exist_UpdateOtherUser_Standard(apstrBaseKouteihyoId)) Then
            Exit Sub
        End If
    End If

    '一時保存に対するチェックは、「作成完了」「一時保存」の両コマンドボタンともに実施
    If (Not afValidate_Exist_UpdateOtherUser_Temporary(apstrBaseKouteihyoId)) Then
        Exit Sub
    End If

    '入力チェックに引っかからなければ、正常設定    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Function afValidate_Exist_UpdateOtherUser_Standard(ByRef rstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser_Standard
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック（作成処理用）
'*  引数        : rstrKouteihyoId：調理工程表ID（IN/OUT）
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時
'*  備考        : HITあり時、調理工程表IDをセットして返す
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser_Standard = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 調理工程表ID FROM [C_調理工程表] WITH(NOLOCK) "
    xSql = xSql & " WHERE [更新日付] >  ?"
    Call xParameterList.AddVarchar(apstrOperationStartDatetime, 19)         '更新日付, varchar(19)
    xSql = xSql & "   AND ("
    xSql = xSql & "     ("
    xSql = xSql & "     調理工程表ID = ?"
    Call xParameterList.AddVarchar(rstrKouteihyoId, 32)                     '調理工程表ID, varchar(32)
    xSql = xSql & "     ) "
    xSql = xSql & "     OR ("
    xSql = xSql & "     企業CD        = ?"
    xSql = xSql & "     AND 業態CD    = ?"
    xSql = xSql & "     AND 店舗CD    = ?"
    xSql = xSql & "     AND ﾒﾆｭｰ区分  = ?"
    xSql = xSql & "     AND ﾒﾆｭｰCD    = ?"
    xSql = xSql & "     AND 新旧区分  = ?"
    xSql = xSql & "     AND ﾚｼﾋﾟ区分  = ?"
    xSql = xSql & "     AND ｻﾌﾞﾒﾆｭｰCD = ?"
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)                '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)               '業態CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)                '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)                'ﾒﾆｭｰ区分, numeric(1, 0)
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)                   'ﾒﾆｭｰCD, varchar(20)
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)              '新旧区分, numeric(1, 0)
    Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)              'ﾚｼﾋﾟ区分, numeric(1, 0)
    Call xParameterList.AddNumeric(aplngBaseSubMenuCode, 8, 0)              'ｻﾌﾞﾒﾆｭｰCD, numeric(8, 0)
    xSql = xSql & "     )"
    xSql = xSql & "   )"

    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser_Standard(makeKouteihyoAjax_validate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザによる更新あり（調理工程表IDを取得）
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        rstrKouteihyoId = CStr(xDBResult.RecordTbl(0, 0))
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser_Standard = True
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


Function afValidate_Exist_UpdateOtherUser_Temporary(ByRef rstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser_Temporary
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック（一時保存用）
'*  引数        : rstrKouteihyoId：調理工程表ID（OUT）
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時
'*  備考        : HITあり時、調理工程表IDをセットして返す
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser_Temporary = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 調理工程表ID FROM [C_一時保存_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [更新日付] >  ?"
    xSql = xSql & "   AND [調理工程表ID] = ?"
    Call xParameterList.AddVarchar(apstrOperationStartDatetime, 19)         '更新日付, varchar(19)
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)

    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser_Temporary(makeKouteihyoAjax_validate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        rstrKouteihyoId = xDBResult.RecordTbl(0, 0)
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser_Temporary = True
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
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        'メッセージは受け側jsで設定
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
,"strKouteihyoId"   : "<% cwStr(apstrBaseKouteihyoId) %>"
}
<%
End Sub
%>
