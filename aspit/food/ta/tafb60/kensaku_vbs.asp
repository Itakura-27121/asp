<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateUriagebi              = cfFormatDateYMD(Now)
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    aplngHyojijun               = P_CON_URIAGE_KINGAKU
    aplngHyojijouken            = P_CON_JUN_URIAGE_ZEIKOMI
    aplngShuturyoku             = P_CON_MEISAI_GOUKEI
    aplngTorikeshiKoumokuHhyoji = P_CON_HYOUJI_SINAI
    aplngTaishoujouken          = P_CON_SEISAN_JIKAN
    aplngShuturyokujun          = P_CON_JIKAN
    aplngShuturyokujun_ABC      = P_CON_KINGAKU_JUN
    apblnIsError                = False
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_SOKUHOU_DATA_NONE
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = P_CON_RESULT_CODE_SOKUHOU_DATA_NONE
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    If apblnIsTenpo Then
        '店舗ログオン時、速報データを取り込む店舗の存在チェック
        If Not afCheckSokuhouTorikomiTenpo() Then
            Exit Sub
        End If
    Else
        '企業リストの存在チェック
        If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_SOKUHOU_DATA_NONE
            Exit sub
        End If
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_SOKUHOU_DATA_NONE
            Exit Sub
        End If
    End If
End Sub

Function afCheckSokuhouTorikomiTenpo()
'************************************************************************
'*  関数名      : Function afCheckSokuhouTorikomiTenpo
'*  機能概要    : 速報データを取り込む店舗かチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckSokuhouTorikomiTenpo = False
        
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [売上速報取込ﾌﾗｸﾞ] = 1"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログオン企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     'ログオン店舗CD, numeric(4, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckSokuhouTorikomiTenpo(default_framework.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afCheckSokuhouTorikomiTenpo = True
    Case SQL_DATA_NONE
        aplngErrorCode = P_CON_RESULT_CODE_NO_SOKUHOU_DATA
        afCheckSokuhouTorikomiTenpo = True
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
     
End Function
%>
