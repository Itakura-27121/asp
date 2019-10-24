<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xDBResult
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateTargetDate    = cfFormatDateYMD(Now)
    aplngDisplayCount   = P_CON_MAX_COUNT_DEFAULT
    
    
    '生産時間帯マスタ存在チェック
    Set xDBResult = afExistsMSeisanJikantai()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("asInitialize_Kensaku(kensaku_vbs.asp)", "生産時間帯マスタが登録されていません。")
        aplngErrorCode = P_CON_RESULT_CODE_SEISAN_JIKANTAI_MASTER_NONE
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    
    If Not(apblnIsTenpo) Then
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
    End If
    
End Sub


Function afExistsMSeisanJikantai()
'************************************************************************
'*  関数名      : Function afExistsMSeisanJikantai
'*  機能概要    : 生産時間帯マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_生産時間帯] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Set afExistsMSeisanJikantai = cfIsExistData(xSql, xParameterList, "afExistsMSeisanJikantai(kensaku_vbs.asp)")
    Set xParameterList = Nothing
    
End Function
%>
