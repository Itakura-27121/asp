<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp
'*  機能概要    : 調理工程表の複写レイヤのTCF090ポップアップ前準備のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim apblnExistKouteihyoOfCopyTo
    Dim apstrChouriKouteihyoIdOfCopyTo
    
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrSourceId           = apRequestDataMap.GetStr("strSourceId")
    apstrChouriKouteihyoId  = apRequestDataMap.GetStr("strChouriKouteihyoId")
    apblnExistKouteihyoOfCopyTo = False
    apstrChouriKouteihyoIdOfCopyTo = "0"
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    Call asCreateJSON_Layer()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngTenpo
    
    Select Case apstrSourceId
    Case "validate"
        '複写元の[C_調理工程表]の存在チェック
        If Not afValidate_Exist_Kouteihyo() Then
            Exit Sub
        End If
        '複写先の[C_調理工程表]の存在チェック
        If Not afGetChouriKouteihyoIdOfCopyTo() Then
            Exit Sub
        End If
    Case "delete"
        '選択メニューの調理工程表IDの一時保存テーブル削除
        objConn.BeginTrans
        If afDelete_KouteihyoTemp() Then
            objConn.CommitTrans
        Else
            objConn.RollbackTrans
            Exit Sub
        End If
    End Select
    
End Sub

Function afValidate_Exist_Kouteihyo()
'************************************************************************
'*  関数名      : Function afValidate_Exist_Kouteihyo
'*  機能概要    : 複写元の[C_調理工程表]の存在チェック
'*  引数        : 無し
'*  戻り値      : True:調理工程表あり(OK)、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_Kouteihyo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [調理工程表ID] = ?"
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID, numeric(32, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_Kouteihyo(kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        afValidate_Exist_Kouteihyo = True
    Case SQL_DATA_NONE
        '他ユーザによる既に削除
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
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

Function afGetChouriKouteihyoIdOfCopyTo()
'************************************************************************
'*  関数名      : Function afGetChouriKouteihyoIdOfCopyTo
'*  機能概要    : 複写先の[C_調理工程表]の存在チェック、兼、[調理工程表ID]の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 以下の変数を更新
'*              : ・apblnExistKouteihyoOfCopyTo    : 複写先の[C_調理工程表]が存在する場合True
'*              : ・apstrChouriKouteihyoIdOfCopyTo : 複写先の[C_調理工程表]が存在する場合[調理工程表ID]
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetChouriKouteihyoIdOfCopyTo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [調理工程表ID] FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                 '企業CD, numeric(8, 0)
    Select Case apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KBN_TENPO)
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = ?"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngGyotaiCode", 0), 4, 0)   '業態CD, numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoCode", 0), 4, 0)    '店舗CD, numeric(4, 0)
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strMenuCd"), 20)                'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngNewOldKubun", 0), 1, 0)      '新旧区分, numeric(1, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetChouriKouteihyoIdOfCopyTo(kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetChouriKouteihyoIdOfCopyTo = True
        apblnExistKouteihyoOfCopyTo = True
        apstrChouriKouteihyoIdOfCopyTo = CStr(xDBResult.FirstData)
    Case SQL_DATA_NONE
        afGetChouriKouteihyoIdOfCopyTo = True
        apblnExistKouteihyoOfCopyTo = False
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

Function afDelete_KouteihyoTemp()
'************************************************************************
'*  関数名      : Function afDelete_KouteihyoTemp
'*  機能概要    : [C_一時保存_調理工程表],[C_一時保存_調理工程表詳細],[C_調理工程表]の削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDelete_KouteihyoTemp = False
    
    Set xParameterList = New ParameterList
    'SQL文（[C_一時保存_調理工程表詳細]の削除）
    xSql = ""
    xSql = xSql & "DELETE FROM [C_一時保存_調理工程表詳細]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = [C_一時保存_調理工程表詳細].[調理工程表ID]"
    xSql = xSql & " AND [C_調理工程表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                 '企業CD, numeric(8, 0)
    Select Case apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KBN_TENPO)
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngGyotaiCode", 0), 4, 0)   '業態CD, numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoCode", 0), 4, 0)    '店舗CD, numeric(4, 0)
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strMenuCd"), 20)                'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngNewOldKubun", 0), 1, 0)      '新旧区分, numeric(1, 0)
    xSql = xSql & ")"
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_KouteihyoTemp(kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp)")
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
    xParameterList.Clear()
    
    
    'SQL文（[C_一時保存_調理工程表]の削除）
    xSql = ""
    xSql = xSql & "DELETE FROM [C_一時保存_調理工程表]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = [C_一時保存_調理工程表].[調理工程表ID]"
    xSql = xSql & " AND [C_調理工程表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                 '企業CD, numeric(8, 0)
    Select Case apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KBN_TENPO)
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngGyotaiCode", 0), 4, 0)   '業態CD, numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoCode", 0), 4, 0)    '店舗CD, numeric(4, 0)
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strMenuCd"), 20)                'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngNewOldKubun", 0), 1, 0)      '新旧区分, numeric(1, 0)
    xSql = xSql & ")"
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_KouteihyoTemp(kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp)")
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
    xParameterList.Clear()
    
    
    'SQL文（[C_調理工程表]の削除・※『[作成日時] = ''』の場合に限る）
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表]"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                 '企業CD, numeric(8, 0)
    Select Case apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KBN_TENPO)
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngGyotaiCode", 0), 4, 0)   '業態CD, numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoCode", 0), 4, 0)    '店舗CD, numeric(4, 0)
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strMenuCd"), 20)                'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngNewOldKubun", 0), 1, 0)      '新旧区分, numeric(1, 0)
    xSql = xSql & " AND [C_調理工程表].[作成日時] = ''"
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_KouteihyoTemp(kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp)")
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
    
    '複写先の[調理工程表ID]の取得
    If Not afGetChouriKouteihyoIdOfCopyTo() Then
        Exit Function
    End If
    
    afDelete_KouteihyoTemp = True
    
End Function



Sub asCreateJSON_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xMessage = "複写元の調理工程表が既に削除されています。調理工程表一覧画面から検索しなおしてください。"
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
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
,"blnExistKouteihyo" : <% cwStr(cfIIf(apblnExistKouteihyoOfCopyTo, "true", "false")) %>
,"strKouteihyoIdOfCopyTo" : "<% cwStr(apstrChouriKouteihyoIdOfCopyTo) %>"
}
<%
End Sub
%>
