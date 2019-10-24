<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xDBResult   
     
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrMenuCodeFrom      = ""
    apstrMenuCodeTo        = ""
    apstrMenuCode          = ""
    aplngMenuCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrMenuName          = ""
    apdateKijunDate        = cfFormatDateYMD(Now)
    aplngDisplayCount      = P_CON_MAX_COUNT_DEFAULT
    apblnToriatsukai       = True
    apblnToriatsukaiMae    = True
    apblnToriatsukaiEnd    = False
    apblnMochikomiAri      = False
    apblnMochidashiAri     = False
    aplngKanriTaisyo       = P_CON_KANRITAISYO_ALL
    
    
    'MNT_生産管理ｺﾝﾄﾛｰﾙの登録が存在するかチェック
    Set xDBResult = afExistsMSeisanControl()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngErrorCode = 105
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not apblnIsTenpo Then
        If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
            aplngErrorCode = 102
            Exit Sub
        End If
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = 101
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '店舗リストの存在チェック
    If Not apblnIsTenpo Then
        If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = 102
            Exit Sub
        End If
    End If
    'メニューグループリストの存在チェック
    If Not cfIsExistMenuGroupList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = 103
        Exit sub
    End If
    'メニュー部門リストの存在チェック
    If Not cfIsExistMenuBumonList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION, agblnDebugMode) Then
        aplngErrorCode = 104
        Exit sub
    End If

End Sub

Function afExistsMSeisanControl()
'************************************************************************
'*  関数名      : Function afExistsMSeisanControl
'*  機能概要    : MNT_生産管理ｺﾝﾄﾛｰﾙ存在チェック
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Set afExistsMSeisanControl = cfIsExistData(xSql, xParameterList, "afExistsMSeisanControl(kensaku_vbs.asp)")
    Set xParameterList = Nothing
    
End Function
%>
