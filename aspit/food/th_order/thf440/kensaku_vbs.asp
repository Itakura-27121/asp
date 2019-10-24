<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateHacchuDateFrom        = cfFormatDateYMD(DateAdd("d",-7,Now))
    apdateHacchuDateTo          = cfFormatDateYMD(Now)
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    aplngHyojijun               = P_CON_HYOJIJUN_TORIKOMI_DATE_DESC
    aplngHacchuDateShiteiMethod = P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If

    'ｿﾌﾒﾘ使用対象企業かどうかのチェック
    If Not afIsExistTenpoListSoftoMerit_Param() Then
        aplngErrorCode = P_CON_RESULT_CODE_NOT_TAISHO_KIGYO_SOFTOMERIT
        Exit Sub
    End If
    
End Sub


Function afIsExistTenpoListSoftoMerit_Param()
'************************************************************************
'*  関数名      : Function afIsExistTenpoListSoftoMerit_Param()
'*  機能概要    : ソフメリ対象企業かどうかのチェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xDBResult

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT 'X'"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & " ON [M_店舗].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & "   AND [M_発注ｺﾝﾄﾛｰﾙ].[ｿﾌﾒﾘ使用ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   'ログオン企業CD, numeric(8,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afIsExistTenpoListSoftoMerit_Param(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    afIsExistTenpoListSoftoMerit_Param = True
End Function
%>
