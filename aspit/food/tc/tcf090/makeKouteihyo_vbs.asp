<!-- makeKouteihyo_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : makeKouteihyo_vbs.asp
'*  機能概要    : 調理工程表作成画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 19.8.6  No.19_020 調理工程表の栄養成分値表示不具合の対応 by tamura
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

Sub asInitialize_InitialLoad()
'************************************************************************
'*  関数名      : Function asInitialize_InitialLoad()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    
    Dim xblnExpandResipe
    Dim xIdx
    Dim xstrRefererURL
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_InitialLoad(makeKouteihyo_vbs.asp)", "調理工程表画面初期表示")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrOperationStartDatetime = cfSetDatetime()
    apstrWorkCreateDate         = cfSetDatetime()
    '調理工程表情報（POST情報）
    apstrBaseKouteihyoId    = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")
    aplngBaseLayoutCode     = apRequestDataMap.GetLng("layoutcode", 0)
    apstrCopyKouteihyoId    = apRequestDataMap.GetStrNullToDefault("copykouteihyoid", "0")
    'メニュー情報（POST情報）
    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)
    aplngBaseZeihyojiKubun    = apRequestDataMap.GetLng("zeihyojiKubun", 0)
 
       '工程区分の取得
    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then    
        aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN
    Else
        If aplngBaseTenpoCode <> 0 Then
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_TENPO
        Else
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_GYOTAI
        End If
    End If

    xstrRefererURL = CStr(Request.ServerVariables("HTTP_REFERER"))
    Call csOutputLogDebug("asInitialize_InitialLoad(makeKouteihyo_vbs.asp)", "HTTP_REFERER:" & xstrRefererURL, agblnDebugMode)

    '＊＊＊＊DB情報取得＊＊＊＊
    'それぞれのエラー時のエラーステータス「aplngErrorCode」を設定すること
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KIGYO_MASTER_NONE)
        Exit Sub
    End If

    '店舗表示順取得
    If (aplngBaseTenpoCode = 0) Then
        aplngTenpoIdx = 0
    Else
        If Not(afGetTenpoHyojiJyun(aplngBaseKigyoCode, aplngBaseTenpoCode, aplngTenpoIdx)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_TENPO_MASTER_NONE)
            Exit Sub
        End If
    End If

    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '--------------------------------------------------
    '各種DB処理
    '--------------------------------------------------
    '＊＊レイアウトCDが無い場合は取得
    If aplngBaseLayoutCode = 0 Then
        If apstrBaseKouteihyoId <> 0 Then
            If Not(afGetBaseLayoutCode(apstrBaseKouteihyoId, aplngBaseLayoutCode)) Then
                aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_LAYOUT_NONE)
                Exit Sub
            End If
        Else
            aplngErrorCode = P_CON_RESULT_CODE_LAYOUT_NONE
            Exit Sub
        End If
    End If

    '＊＊FDB使用有無確認(M_企業修正へのアクセス)
    If (Not afGetFDBUseFlag(aplngBaseKigyoCode, apblnUseFDB)) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KIGYO_MASTER_NONE)
        Exit Sub
    End If


    '＊＊調理工程表、一時保存調理工程表の情報を取得する
    If apstrCopyKouteihyoId = "0" Then
        '複写指定なしなので、通常指定の調理工程表IDで調理工程表の情報を取得
        If apstrBaseKouteihyoId <> "0" Then
            '調理工程表の取得（apStandard_ChouriKouteihyo）
            If (Not afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
                aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_ERROR)
                Exit Sub
            End If
            '調理工程表詳細の取得（apStandard_ChouriKouteihyoDetail）
            If (Not afGetStandard_ChouriKouteiDetailById(apstrBaseKouteihyoId)) Then
                Select Case aplngResultCode
                    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG
                        aplngErrorCode = aplngResultCode
                        Exit Sub
                    Case Else
                        'NOTFOUNDの場合、処理続行（一時保存のみ実行の場合は詳細が無い場合あり）
                End Select
            End If

            '一時保存_調理工程表の取得（apTemporary_ChouriKouteihyo）
            If (Not afGetTemporary_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
                If apDBResult_Temporary_ChouriKouteihyo.Code = SQL_DATA_NONE Then
                    'NOTFOUNDの場合
                    If InStr(xstrRefererURL, apSpec.strId) Then
                        '前画面が自画面（一時保存からの再開）の場合、一時保存データが無い＝他ユーザーにすでに一時保存が消されている
                        aplngErrorCode = P_CON_RESULT_CODE_TEMPORARY_DELETED
                        Exit Sub
                    End If
                Else
                    aplngErrorCode = aplngResultCode
                    Exit Sub
                End If
            End If
            If apDBResult_Temporary_ChouriKouteihyo.Code <> SQL_DATA_NONE Then
                '一時保存_調理工程表詳細の取得（apTemporary_ChouriKouteihyoDetail）
                If (Not afGetTemporary_ChouriKouteiDetailById(apstrBaseKouteihyoId)) Then
                    aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_TEMP_ERROR)
                    Exit Sub
                End If
            End If
        End If
    Else
        '複写指定ありなので、複写元の調理工程表IDで調理工程表の情報を取得

        '複写元の工程表IDで、調理工程表の取得（apStandard_ChouriKouteihyo）
        If (Not afGetStandard_ChouriKouteihyoById(apstrCopyKouteihyoId)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_ERROR)
            Exit Sub
        End If
        '複写元の工程表IDで、調理工程表詳細の取得（apStandard_ChouriKouteihyoDetail）
        If (Not afGetStandard_ChouriKouteiDetailById(apstrCopyKouteihyoId)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_ERROR)
            Exit Sub
        End If
    End If


    '＊＊作成、公開ステータスの設定
    Call asSetCreateStatus()
    Call asSetKoukaiStatus()

    '＊＊初期値のDictionary取得
    Set apDicInitialValues = afMakeInitialValuesDictionaryTableMain()

    '＊＊最新公開情報の取得
    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            If (Not afGetHistoryLatest_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
                aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR)
                Exit Sub
            End If
            If (Not afGetHistoryLatest_ChouriKouteiDetailById(CStr(apDBResult_History_ChouriKouteihyo.RecordTbl(0, 0)))) Then
                aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR)
                Exit Sub
            End If
    End Select

    '＊＊レイアウトの情報を取得する（aplngBaseLayoutCodeは設定が前提（事前にエラーチェックしてある）
    'レイアウト詳細の取得（apLayoutDetail）
    If (Not afGetLayoutDetailJoin(aplngBaseLayoutCode)) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_LAYOUT_ERROR)
        Exit Sub
    End If

    '＊＊各タブ機能の使用判定
    apblnUseMenu     = True
    apblnUseShokuzai = afCheckChyohyoKoumokuExists("R05_00")
    apblnUseAllergen = afCheckChyohyoKoumokuExists("R11_A00")
    apblnUseCallory  = afCheckChyohyoKoumokuExists("R11_N00")

    '調理工程タブは３つの帳票項目IDの確認が必要
    apblnUseKoutei   = afCheckChyohyoKoumokuExists("R07_00")
    If Not apblnUseKoutei Then
        apblnUseKoutei   = afCheckChyohyoKoumokuExists("R08_01")
    End If
    If Not apblnUseKoutei Then
        apblnUseKoutei   = afCheckChyohyoKoumokuExists("R10_01")
    End If

    '＊＊メニューの情報を取得する
    'メニュー総合
    If (Not afGetMenuInformation()) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_MENU_ERROR)
        Exit Sub
    End If

    'ﾚｼﾋﾟ区分（レシピ設定単位）取得
    If (Not afGetRecipeSetteiTani(aplngBaseRecipeKubun)) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR)
        Exit Sub
    End If

    '半製品でない場合もレシピ取得時に使うので、業態・店舗の場合の固定値「1」を先にセットしておく
    apcurMasterAmount = 1
    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
        '半製品のレシピ登録数を取得
        If (Not afGetHanseihinRecipeTourokuSu(apcurMasterAmount, apstrBaseMenuCode, aplngBaseKigyoCode, aplngBaseGyotaiCode, aplngBaseNewOldKubun, aplngBaseRecipeKubun)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_MENU_ERROR)
            Exit Sub
        End If
    End If

    '基準日は「レシピ」または「アレルゲン（FDB）」双方で使用する
    If apblnUseShokuzai Or _
       (apblnUseFDB And (apblnUseAllergen Or apblnUseCallory)) Then
        '基準日取得
        If (Not afGetBaseDateForRecipeInfo(apstrRecipeBaseDate)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_MENU_ERROR)
            Exit Sub
        End IF
    End If

    '＊＊食材の情報を取得する
    If apblnUseShokuzai Then
        'レシピ展開
        '展開要否判定
        If (afGetNecessityOfExpandRecipe(xblnExpandResipe)) Then
            If xblnExpandResipe Then
                'レシピ展開対象へデータ登録
                If (Not afInsertWMRecipeExpandTarget()) Then
                    aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR)
                    Exit Sub
                End If
                'レシピ展開実施
                If (Not afExpandRecipe()) Then
                    'MEMO：レシピ展開DLLのCall不可の環境場合は、Exit無しとすること
                    aplngErrorCode = P_CON_RESULT_CODE_RECIPE_EXPAND_RUN_ERROR
                    Exit Sub
                End If
            End If
        Else
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR)
            Exit Sub
        End If

        'レシピView内容取得
        If (Not afGetRecipeListForRecipeInfo(apstrRecipeBaseDate)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR)
            Exit Sub
        End If

    End If

    'アレルゲン情報取得(共通)
    If (Not afGetChohyoKoumokuAllergenCommon()) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_ALLERGEN_GET_ERROR)
        Exit Sub
    End If

    '＊＊調理工程表のアレルゲン、カロリー情報を取得する
    If apblnUseAllergen Then
        '調理工程表のアレルゲン情報取得
        If (Not afGetChohyoKoumokuAllergen()) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_ALLERGEN_GET_ERROR)
            Exit Sub
        End If
    End If
    If apblnUseCallory Then
        '調理工程表のカロリー情報取得
        If (Not afGetChohyoKoumokuCalory()) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_CALLORY_GET_ERROR)
            Exit Sub
        End If
    End If

    '＊＊FDBアレルゲン情報を取得する
    If apblnUseFDB And (apblnUseAllergen Or apblnUseCallory) Then
        If (Not afGetFDBAllergenInformation(apstrRecipeBaseDate)) Then
            aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_SAFTYFOOD_INFO_GET_ERROR)
            Exit Sub
        End If
    End If

End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OIN)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        'NOTFOUND時はエラー扱い（ステータスTrueにはしない）
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetKessanDayGatsudoFlg(makeKouteihyo_vbs.asp)", "M_企業【NOTFOUND】", agblnDebugMode)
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


Function afGetTenpoHyojiJyun(ByVal vlngKigyoCd, ByVal vlngTenpoCd, ByRef rlngTenpoIdx)
'************************************************************************
'*  関数名      : Function afGetTenpoHyojiJyun
'*  機能概要    : 表示順の取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByRef vlngTenpoCd    : 店舗CD(IN)
'*              : ByRef rlngTenpoIdx   : 取得表示順(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTenpoHyojiJyun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT WK_店舗.表示順 FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = ? "
    xSql = xSql & "   AND WK_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoHyojiJyun(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngTenpoIdx = CLng(xDBResult.RecordTbl(0,0))
        afGetTenpoHyojiJyun = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetTenpoHyojiJyun(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetTenpoHyojiJyun(makeKouteihyo_vbs.asp)", "店舗【NOTFOUND】", agblnDebugMode)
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


Function afGetBaseLayoutCode(ByVal vstrKouteihyoId ,ByRef rlngLayoutCode)
'************************************************************************
'*  関数名      : Function afGetBaseLayoutCode
'*  機能概要    : レイアウトCDの取得
'*  引数        : ByVal vstrKouteihyoId: 調理工程表ID(IN)
'*              : ByRef rlngLayoutCode : 取得表示順(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : レイアウトCDの指定がない場合、調理工程表IDを元にレイアウトCDを取得する
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetBaseLayoutCode = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   ISNULL([C_一時保存_調理工程表].[選択レイアウトCD], [C_調理工程表].[選択レイアウトCD]) AS 選択レイアウトCD "
    xSql = xSql & " FROM [C_調理工程表] WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN [C_一時保存_調理工程表] WITH(NOLOCK) "
    xSql = xSql & "   ON [C_調理工程表].[調理工程表ID] = [C_一時保存_調理工程表].[調理工程表ID] "
    xSql = xSql & " WHERE "
    xSql = xSql & "   [C_調理工程表].[調理工程表ID] = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)     '調理工程表ID:numeric(32, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetBaseLayoutCode(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetBaseLayoutCode = True
        rlngLayoutCode = CLng(xDBResult.RecordTbl(0, 0))
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetBaseLayoutCode(makeKouteihyo_vbs.asp)", "C_調理工程表【NOTFOUND】", agblnDebugMode)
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


Function afGetChohyoKoumokuAllergenCommon()
'************************************************************************
'*  関数名      : Function afGetChohyoKoumokuAllergenCommon
'*  機能概要    : MNT_調理工程表_帳票項目IDからアレルゲンの情報を取得（共通）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.5.8   V2A9-98 食の安心情報サービス　リニューアル（s-1162） 新規作成 by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult

    afGetChohyoKoumokuAllergenCommon = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [標準内容] "
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [MNT_調理工程表_帳票項目ID_アレルゲン項目] WITH (NOLOCK) "
    xSql = xSql & "    ON [MNT_調理工程表_帳票項目ID].[帳票項目ID] = [MNT_調理工程表_帳票項目ID_アレルゲン項目].[帳票項目ID] "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [MNT_調理工程表_帳票項目ID_アレルゲン項目].[帳票項目ID] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetChohyoKoumokuAllergenCommon(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 1 To xDBResult.RecordCnt 
            aparrAllergenName(xIdx) = Cstr(xDBResult.RecordTbl(0, xIdx - 1))
        Next
        afGetChohyoKoumokuAllergenCommon = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputSqlLogError_Param("afGetChohyoKoumokuAllergenCommon(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetChohyoKoumokuAllergenCommon(makeKouteihyo_vbs.asp)", "MNT_調理工程表_帳票項目ID【NOTFOUND】", agblnDebugMode)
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

Function afGetChohyoKoumokuAllergen()
'************************************************************************
'*  関数名      : Function afGetChohyoKoumokuAllergen
'*  機能概要    : MNT_調理工程表_帳票項目IDからアレルゲンの情報を取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult
    
    afGetChohyoKoumokuAllergen = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [帳票項目ID] "
    xSql = xSql & "  ,[列バイト数] "
    xSql = xSql & "  ,[行数] "
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "  帳票項目ID BETWEEN ? AND ? "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [帳票項目ID] "

    Call xParameterList.AddVarchar("R11_A01", 7)     '帳票項目ID:varchar(7)
    Call xParameterList.AddVarchar("R11_A" & P_CON_ALLERGEN_COUNT_MAX, 7)     '帳票項目ID:varchar(7)
    
    Set apDBResult_ChohyoKoumokuAllergen = cfSelectArrayData(xSql, xParameterList, "afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp)")
    Select Case apDBResult_ChohyoKoumokuAllergen.Code
    Case SQL_SUCCESS
        afGetChohyoKoumokuAllergen = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputSqlLogError_Param("afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp)", "MNT_調理工程表_帳票項目ID【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_ChohyoKoumokuAllergen.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    '表示順取得
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "    row_number()　OVER(ORDER BY [MNT_調理工程表_帳票項目ID].[帳票項目ID] ASC) AS 項番 "
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [MNT_調理工程表_帳票項目ID_アレルゲン項目] WITH (NOLOCK) "
    xSql = xSql & "    ON [MNT_調理工程表_帳票項目ID].[帳票項目ID] = [MNT_調理工程表_帳票項目ID_アレルゲン項目].[帳票項目ID] "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [MNT_調理工程表_帳票項目ID_アレルゲン項目].[表示順] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 1 To xDBResult.RecordCnt 
            aparrDisplayOrder(xIdx) = Cstr(xDBResult.RecordTbl(0, xIdx - 1))
        Next
        afGetChohyoKoumokuAllergen = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputSqlLogError_Param("afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetChohyoKoumokuAllergen(makeKouteihyo_vbs.asp)", "MNT_調理工程表_帳票項目ID【NOTFOUND】", agblnDebugMode)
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


Function afGetChohyoKoumokuCalory()
'************************************************************************
'*  関数名      : Function afGetChohyoKoumokuCalory
'*  機能概要    : MNT_調理工程表_帳票項目IDからカロリーの情報を取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetChohyoKoumokuCalory = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [帳票項目ID] "
    xSql = xSql & "  ,[列バイト数] "
    xSql = xSql & "  ,[行数] "
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "  帳票項目ID BETWEEN ? AND ? "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [帳票項目ID] "

    Call xParameterList.AddVarchar("R11_N01", 7)     '帳票項目ID:varchar(7)
    Call xParameterList.AddVarchar("R11_N06", 7)     '帳票項目ID:varchar(7)
    
    Set apDBResult_ChohyoKoumokuCalory = cfSelectArrayData(xSql, xParameterList, "afGetChohyoKoumokuCalory(makeKouteihyo_vbs.asp)")
    Select Case apDBResult_ChohyoKoumokuCalory.Code
    Case SQL_SUCCESS
        afGetChohyoKoumokuCalory = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputSqlLogError_Param("afGetChohyoKoumokuCalory(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetChohyoKoumokuCalory(makeKouteihyo_vbs.asp)", "MNT_調理工程表_帳票項目ID【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_ChohyoKoumokuCalory.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afGetFDBAllergenInformation(ByVal vstrBaseDate)
'************************************************************************
'*  関数名      : Function afGetFDBAllergenInformation
'*  機能概要    : FDBのアレルゲン情報を取得する
'*  引数        : vstrBaseDate：基準日
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 19.8.6  No.19_020 調理工程表の栄養成分値表示不具合の対応 by tamura
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetFDBAllergenInformation = False

    Set xParameterList = New ParameterList
    xSql = ""

    xSql = xSql & "SELECT "
    'aparrNutritionName(1) = 「熱量」
    xSql = xSql & "  ISNULL(CASE WHEN SUM(" & aparrNutritionName(1) & "未入力あり) > 0 THEN -1 ELSE SUM(実" & aparrNutritionName(1) &  ") END, -1) AS " & aparrNutritionName(1) & "集計 "

    For xIdx = 1 To P_CON_ALLERGEN_COUNT_MAX
        'aparrAllergenName(xIdx) = 「小麦」や「えび」などの名称
        xSql = xSql & "  , CASE WHEN COUNT(アレルゲン_" & xIdx & "_1) = 0 THEN '0' "   'HIT0件（レシピ組の食材が０）の場合は、0：未定義
        xSql = xSql & "         WHEN SUM(アレルゲン_" & xIdx & "_1) > 0 THEN '1' "     'アレルゲン_＊＊_1（含む）が１つ以上の場合、1：含む
        xSql = xSql & "         WHEN SUM(アレルゲン_" & xIdx & "_9) > 0 THEN '*' "     'アレルゲン_＊＊_*（後日登録）が１つ以上の場合、*：後日登録
        xSql = xSql & "         WHEN SUM(アレルゲン_" & xIdx & "_0) > 0 THEN '0' "     'アレルゲン_＊＊_0（未定義）が１つ以上の場合、0：未定義
        xSql = xSql & "         ELSE '2' "                                             '上記以外：2：含まない
        xSql = xSql & "    END AS " & aparrAllergenName(xIdx)
    Next

    'aparrNutritionName(xIdx) = 「たんぱく質」などの栄養成分の名称
    For xIdx = 2 To P_CON_CALORY_COUNT_MAX
            xSql = xSql & " , ISNULL(CASE WHEN SUM(" & aparrNutritionName(xIdx) & "未入力あり) > 0 THEN -1 ELSE SUM(実" & aparrNutritionName(xIdx) &  ") END, -1) AS " & aparrNutritionName(xIdx) & "集計 "
    Next

    xSql = xSql & "  FROM ( "

    '集計前のSELECT状態　ここから
    xSql = xSql & "   SELECT "
    xSql = xSql & "       商品関連JOIN.企業CD "
    xSql = xSql & "     , 商品関連JOIN.業態CD "
    xSql = xSql & "     , 商品関連JOIN.店舗CD "
    xSql = xSql & "     , 商品関連JOIN.企業食材CD "
    xSql = xSql & "     , 商品関連JOIN.食材調理利用量 "
    xSql = xSql & "     , 商品関連JOIN.業者CD "
    xSql = xSql & "     , 商品関連JOIN.業者食材CD "
    xSql = xSql & "     , M_栄養成分計算.換算係数 "
    For xIdx = 1 To P_CON_CALORY_COUNT_MAX
        xSql = xSql & "     , M_栄養成分計算." & aparrNutritionName(xIdx)
        xSql = xSql & "     , ISNULL(食材使用量,0) * ISNULL(M_栄養成分計算." & aparrNutritionName(xIdx) & ",0) * ? / ISNULL(M_栄養成分計算.換算係数, 1)  AS 実" & aparrNutritionName(xIdx)
        Call xParameterList.AddNumeric(apcurMasterAmount, 9, 3)               'レシピ登録量:numeric(9, 3)
        xSql = xSql & "     , CASE WHEN "
        xSql = xSql & "         CASE WHEN 商品関連JOIN.TBLFLG = 1 THEN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.共通商品コード "
        xSql = xSql & "              ELSE M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード "
        xSql = xSql & "         END IS NULL "
        xSql = xSql & "           OR "
        xSql = xSql & "         M_栄養成分計算." & aparrNutritionName(xIdx) & " IS NULL "
        xSql = xSql & "         THEN 1 ELSE 0 "
        xSql = xSql & "       END AS " & aparrNutritionName(xIdx) & "未入力あり "
    Next

    For xIdx = 1 To P_CON_ALLERGEN_COUNT_MAX
        xSql = xSql & "     , CASE WHEN "
        xSql = xSql & "         CASE WHEN 商品関連JOIN.TBLFLG = 1 THEN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "              ELSE  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "         END = '1' THEN 1 ELSE 0 " '1（含む）だったら、「1」を設定
        xSql = xSql & "       END AS アレルゲン_" & xIdx & "_1 "
        xSql = xSql & "     , CASE WHEN "
        xSql = xSql & "         ISNULL(CASE WHEN 商品関連JOIN.TBLFLG = 1 THEN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "                      ELSE  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "                END, '') = '' OR "
        xSql = xSql & "         CASE WHEN 商品関連JOIN.TBLFLG = 1 THEN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "              ELSE  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "         END = '' "
        xSql = xSql & "         THEN 1 ELSE 0 " '0（未入力）だったら、「1」を設定
        xSql = xSql & "       END AS アレルゲン_" & xIdx & "_0 "
        xSql = xSql & "     , CASE WHEN "
        xSql = xSql & "         CASE WHEN 商品関連JOIN.TBLFLG = 1 THEN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "              ELSE  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & aparrAllergenName(xIdx) & "] "
        xSql = xSql & "         END = '*' THEN 1 ELSE 0 " '1（含む）だったら、「1」を設定
        xSql = xSql & "       END AS アレルゲン_" & xIdx & "_9 "
    Next
    xSql = xSql & "   FROM ( "

    '「VC_調理工程_レシピ展開＊＊＊＊」と「M_FDB商品関連＊＊＊＊」のJOIN結果　ここから
    xSql = xSql & "       SELECT "
    xSql = xSql & "           レシピ展開VIEW.企業CD "
    xSql = xSql & "         , レシピ展開VIEW.業態CD "
    xSql = xSql & "         , レシピ展開VIEW.店舗CD "
    xSql = xSql & "         , レシピ展開VIEW.企業食材CD "
    xSql = xSql & "         , レシピ展開VIEW.食材調理利用量 "
    xSql = xSql & "         , レシピ展開VIEW.食材使用量 "
    xSql = xSql & "         , レシピ展開VIEW.業者CD "
    xSql = xSql & "         , レシピ展開VIEW.業者食材CD "
    xSql = xSql & "         , CASE  "
    xSql = xSql & "           WHEN 優先FDB1.メーカーコード IS NOT NULL THEN 優先FDB1.メーカーコード  "
    xSql = xSql & "           WHEN 優先FDB2.メーカーコード IS NOT NULL THEN 優先FDB2.メーカーコード  "
    xSql = xSql & "           WHEN 優先FDB3.メーカーコード IS NOT NULL THEN 優先FDB3.メーカーコード  "
    xSql = xSql & "           ELSE ''  "
    xSql = xSql & "           END AS メーカーコード "
    xSql = xSql & "         , CASE  "
    xSql = xSql & "           WHEN 優先FDB1.メーカープライベートコード IS NOT NULL THEN 優先FDB1.メーカープライベートコード  "
    xSql = xSql & "           WHEN 優先FDB2.メーカープライベートコード IS NOT NULL THEN 優先FDB2.メーカープライベートコード  "
    xSql = xSql & "           WHEN 優先FDB3.メーカープライベートコード IS NOT NULL THEN 優先FDB3.メーカープライベートコード  "
    xSql = xSql & "           ELSE ''  "
    xSql = xSql & "           END AS メーカープライベートコード "
    xSql = xSql & "         , CASE  "
    xSql = xSql & "           WHEN 優先FDB1.共通商品コード IS NOT NULL THEN 優先FDB1.共通商品コード  "
    xSql = xSql & "           WHEN 優先FDB2.共通商品コード IS NOT NULL THEN 優先FDB2.共通商品コード  "
    xSql = xSql & "           WHEN 優先FDB3.共通商品コード IS NOT NULL THEN 優先FDB3.共通商品コード  "
    xSql = xSql & "           ELSE ''  "
    xSql = xSql & "           END AS 共通商品コード "
    xSql = xSql & "         , CASE  "
    xSql = xSql & "           WHEN 優先FDB1.FDBFLG IS NOT NULL THEN 優先FDB1.FDBFLG  "
    xSql = xSql & "           WHEN 優先FDB2.FDBFLG IS NOT NULL THEN 優先FDB2.FDBFLG  "
    xSql = xSql & "           WHEN 優先FDB3.FDBFLG IS NOT NULL THEN 優先FDB3.FDBFLG  "
    xSql = xSql & "           ELSE - 1  "
    xSql = xSql & "           END AS FDBFLG "
    xSql = xSql & "         , CASE  "
    xSql = xSql & "           WHEN 優先FDB1.TBLFLG IS NOT NULL THEN 優先FDB1.TBLFLG "
    xSql = xSql & "           ELSE - 1 "
    xSql = xSql & "           END AS TBLFLG "
    xSql = xSql & "       FROM ( "

    '「VC_調理工程_レシピ展開＊＊＊＊」のSELECT　ここから
    xSql = xSql & "         SELECT"
    xSql = xSql & "           企業CD"
    xSql = xSql & "          ,業態CD"
    xSql = xSql & "          ,店舗CD"
    xSql = xSql & "          ,企業食材CD"
    xSql = xSql & "          ,食材調理利用量"
    xSql = xSql & "          ,食材使用量"
    xSql = xSql & "          ,食材調理単位"
    xSql = xSql & "          ,CASE WHEN [新仕入先開始日] <= ? THEN [新仕入先CD] ELSE [旧仕入先CD] END AS 業者CD"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & "          ,CASE WHEN [新仕入先開始日] <= ? THEN [新業者食材CD] ELSE [旧業者食材CD] END AS 業者食材CD"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "           FROM [VC_調理工程_レシピ展開_半製品_企業用] VIEW_BASE WITH(NOLOCK) "
            xSql = xSql & "           WHERE [企業CD] = ?"
            xSql = xSql & "           AND [業態CD] = 0"
            xSql = xSql & "           AND [店舗CD] = 0"
            xSql = xSql & "           AND [半製品企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        Else
            xSql = xSql & "           FROM [VC_調理工程_レシピ展開_半製品_店舗用] VIEW_BASE WITH(NOLOCK) "
            xSql = xSql & "           WHERE [企業CD] = ?"
            xSql = xSql & "           AND [店舗CD] = ?"
            xSql = xSql & "           AND [半製品企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        End If

    Else
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "           FROM [VC_調理工程_レシピ展開_メニュー_業態用] VIEW_BASE WITH(NOLOCK) "
            xSql = xSql & "           WHERE [企業CD] = ?"
            xSql = xSql & "           AND [業態CD] = ?"
            xSql = xSql & "           AND [店舗CD] = ?"
            xSql = xSql & "           AND [メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)           '業態CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        Else
            xSql = xSql & "           FROM [VC_調理工程_レシピ展開_メニュー_店舗用] VIEW_BASE WITH(NOLOCK) "
            xSql = xSql & "           WHERE [企業CD] = ?"
            xSql = xSql & "           AND [店舗CD] = ?"
            xSql = xSql & "           AND [メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        End If
    End If
    xSql = xSql & "           AND [開始日] <= ?"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & "           AND [終了日] > ?"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    'MEMO：半製品でない食材は抽出対象
    '      半製品の場合は、「階層番号＝4（下の階層がないのでレシピ展開されない）」か、「階層が1～3だがレシピ展開されていないもの」を抽出対象とする
    xSql = xSql & "           AND (([半製品区分] = 0) OR "
    xSql = xSql & "                ([半製品区分] = 1 AND [階層番号] = 4) OR "
    xSql = xSql & "                ([半製品区分] = 1 AND NOT EXISTS( "
    xSql = xSql & "                     SELECT * "
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "             FROM [VC_調理工程_レシピ展開_半製品_企業用] VIEW_EXISTS WITH(NOLOCK) "
        Else
            xSql = xSql & "             FROM [VC_調理工程_レシピ展開_半製品_店舗用] VIEW_EXISTS WITH(NOLOCK) "
        End If
    Else
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "             FROM [VC_調理工程_レシピ展開_メニュー_業態用] VIEW_EXISTS WITH(NOLOCK) "
        Else
            xSql = xSql & "             FROM [VC_調理工程_レシピ展開_メニュー_店舗用] VIEW_EXISTS WITH(NOLOCK) "
        End If
    End If
    xSql = xSql & "                     WHERE "
    xSql = xSql & "                         ( "
    xSql = xSql & "                           (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 1 AND VIEW_EXISTS.[階層番号] = 2 "
    xSql = xSql & "                             AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[企業食材CD] "
    xSql = xSql & "                           ) OR"
    xSql = xSql & "                           (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 2 AND VIEW_EXISTS.[階層番号] = 3 "
    xSql = xSql & "                             AND VIEW_EXISTS.[上位半製品CD2] = VIEW_BASE.[企業食材CD] AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[上位半製品CD1]  "
    xSql = xSql & "                           ) OR "
    xSql = xSql & "                           (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 3 AND VIEW_EXISTS.[階層番号] = 4 "
    xSql = xSql & "                             AND VIEW_EXISTS.[上位半製品CD3] = VIEW_BASE.[企業食材CD] AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[上位半製品CD1] AND VIEW_EXISTS.[上位半製品CD2] = VIEW_BASE.[上位半製品CD2]  "
    xSql = xSql & "                           ) "
    xSql = xSql & "                         ) "
    xSql = xSql & "                         AND VIEW_EXISTS.[企業CD] = VIEW_BASE.[企業CD] "
    xSql = xSql & "                         AND VIEW_EXISTS.[業態CD] = VIEW_BASE.[業態CD] "
    xSql = xSql & "                         AND VIEW_EXISTS.[店舗CD] = VIEW_BASE.[店舗CD] "
    xSql = xSql & "                         AND VIEW_EXISTS.[開始日] <= ? "
    xSql = xSql & "                         AND VIEW_EXISTS.[終了日] > ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '開始日:varchar(10)
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '終了日:varchar(10)
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        xSql = xSql & "                     AND VIEW_EXISTS.[半製品企業食材CD] = VIEW_BASE.[半製品企業食材CD] "
    Else
        xSql = xSql & "                     AND VIEW_EXISTS.[メニューCD] = VIEW_BASE.[メニューCD] "
    End If
    xSql = xSql & "               ))) "
    '「VC_調理工程_レシピ展開＊＊＊＊」のSELECT　ここまで

    xSql = xSql & "         ) レシピ展開VIEW  "
    xSql = xSql & "         LEFT JOIN M_FDB商品関連_企業 AS 優先FDB1 WITH(NOLOCK) "
    xSql = xSql & "           ON 優先FDB1.業者CD = レシピ展開VIEW.業者CD  "
    xSql = xSql & "           AND 優先FDB1.業者食材CD = レシピ展開VIEW.業者食材CD  "
    xSql = xSql & "           AND 優先FDB1.企業CD = ? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & "         LEFT JOIN M_FDB商品関連 AS 優先FDB2 WITH(NOLOCK) "
    xSql = xSql & "           ON 優先FDB2.業者CD = レシピ展開VIEW.業者CD  "
    xSql = xSql & "           AND 優先FDB2.業者食材CD = レシピ展開VIEW.業者食材CD  "
    xSql = xSql & "           AND 優先FDB2.企業CD = ? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & "         LEFT JOIN M_FDB商品関連 AS 優先FDB3 WITH(NOLOCK) "
    xSql = xSql & "           ON 優先FDB3.業者CD = レシピ展開VIEW.業者CD  "
    xSql = xSql & "           AND 優先FDB3.業者食材CD = レシピ展開VIEW.業者食材CD  "
    xSql = xSql & "           AND 優先FDB3.企業CD = 0 "
    '「VC_調理工程_レシピ展開＊＊＊＊」と「M_FDB商品関連＊＊＊＊」のJOIN結果　ここまで

    xSql = xSql & "       ) 商品関連JOIN "
    xSql = xSql & "     LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 WITH(NOLOCK) "
    xSql = xSql & "       ON  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.企業CD = 商品関連JOIN.企業CD "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.メーカーコード = 商品関連JOIN.メーカーコード "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.メーカープライベートコード = 商品関連JOIN.メーカープライベートコード "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業.共通商品コード = 商品関連JOIN.共通商品コード "
    xSql = xSql & "     LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
    xSql = xSql & "       ON  M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD = CASE WHEN 商品関連JOIN.FDBFLG = 1 THEN 0 "
    xSql = xSql & "                                                ELSE 商品関連JOIN.業者CD "
    xSql = xSql & "                                           END "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード = 商品関連JOIN.メーカーコード "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = 商品関連JOIN.メーカープライベートコード "
    xSql = xSql & "       AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード = 商品関連JOIN.共通商品コード "
    xSql = xSql & "     LEFT JOIN M_栄養成分計算 WITH(NOLOCK) "
    xSql = xSql & "       ON  M_栄養成分計算.企業CD = 商品関連JOIN.企業CD "
    xSql = xSql & "       AND M_栄養成分計算.企業食材CD = 商品関連JOIN.企業食材CD "
    xSql = xSql & "       AND M_栄養成分計算.業者CD = 商品関連JOIN.業者CD "
    xSql = xSql & "       AND M_栄養成分計算.業者食材CD = 商品関連JOIN.業者食材CD "
    '集計前のSELECT状態　ここまで

    xSql = xSql & "  ) 集計TABLE "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFDBAllergenInformation(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '処理続行
    Case SQL_DATA_NONE
        Call csOutputLogDebug("afGetFDBAllergenInformation(makeKouteihyo_vbs.asp)", "FDBのアレルゲン情報詳細【NOTFOUND】", agblnDebugMode)
        'NOTFOUND時は、Dictionaryをデータ無し状態にして終了
        Set apDicInitialValuesFDBAllergen = CreateObject("Scripting.Dictionary")
        '栄養成分の値を-1にセット（未入力あり）
        For xIdx = 1 To P_CON_CALORY_COUNT_MAX
            apDicInitialValuesFDBAllergen.Add aparrNutritionName(xIdx), -1
        Next
        afGetFDBAllergenInformation = True
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    '取得結果をDictionaryで保持

    Set apDicInitialValuesFDBAllergen = CreateObject("Scripting.Dictionary")
    '熱量をセット
     apDicInitialValuesFDBAllergen.Add aparrNutritionName(1), xDBResult.RecordTbl(0, 0)
    
    'アレルゲン項目の値をセット
    For xIdx = 1 To P_CON_ALLERGEN_COUNT_MAX
        apDicInitialValuesFDBAllergen.Add aparrAllergenName(xIdx), xDBResult.RecordTbl(xIdx, 0) 
    Next

    '栄養成分の値をセット
    For xIdx = 2 To P_CON_CALORY_COUNT_MAX
        apDicInitialValuesFDBAllergen.Add aparrNutritionName(xIdx), xDBResult.RecordTbl(P_CON_ALLERGEN_COUNT_MAX + xIdx - 1, 0) 'アレルゲン項目の次の値からになる
    Next

    afGetFDBAllergenInformation = True

End Function


Function afGetHanseihinRecipeTourokuSu(ByRef rcurMasterAmount, ByVal vstrMenuCode, ByVal vlngKigyoCode, ByVal vlngGyotaiCode, ByVal vNewOldKubun, ByVal vlngRecipeKubun)
'************************************************************************
'*  関数名      : Function afGetHanseihinRecipeTourokuSu
'*  機能概要    : M_ﾚｼﾋﾟから、レシピ登録数を取得（新旧判断あり）
'*  引数        : ByVal rcurMasterAmount: レシピ登録数（マスタ値：OUT）
'*                ByVal vlngMenuCode    : メニューCD
'*                ByVal vlngKigyoCode   : 企業CD
'*                ByVal vlngGyotaiCode  : 業態CD
'*                ByVal vNewOldKubun    : 新旧区分
'*                ByVal vlngRecipeKubun : レシピ区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetHanseihinRecipeTourokuSu = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 [レシピ登録数] "
    xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
    xSql = xSql & " WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCode, 8, 0)     '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = ? "
    Call xParameterList.AddNumeric(vlngGyotaiCode, 4, 0)    '業態CD:Numeric(4, 0)
    xSql = xSql & " AND [ﾒﾆｭｰ区分] = 1 "
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ? "
    Call xParameterList.AddVarchar(vstrMenuCode, 20)        'ﾒﾆｭｰCD:varchar(20)
    If (vNewOldKubun = P_CON_NEWOLD_KUBUN_NEW) Then
        xSql = xSql & " AND [新旧区分] IN (0, 2) "
    Else
        xSql = xSql & " AND [新旧区分] = 0 "
    End If
    xSql = xSql & " AND [ﾚｼﾋﾟ区分] = ? "
    Call xParameterList.AddNumeric(vlngRecipeKubun, 1, 0)   'ﾚｼﾋﾟ区分:Numeric(1, 0)
    xSql = xSql & " ORDER BY [新旧区分] DESC "

    Set apDBResult_Hanseihin = cfSelectFirstData(xSql, xParameterList, "afGetHanseihinRecipeTourokuSu(makeKouteihyo_vbs.asp)")
    Select Case apDBResult_Hanseihin.Code
    Case SQL_SUCCESS
        rcurMasterAmount = CCur(apDBResult_Hanseihin.RecordTbl(0, 0))
        afGetHanseihinRecipeTourokuSu = True
    Case SQL_DATA_NONE
        'NOTFOUND時は「１」をセットしてTrueで終了
        rcurMasterAmount = 1
        Call csOutputLogDebug("afGetHanseihinRecipeTourokuSu(makeKouteihyo_vbs.asp)", "M_ﾚｼﾋﾟ【NOTFOUND】のため、レシピ登録数は「1」を設定", agblnDebugMode)
        afGetHanseihinRecipeTourokuSu = True
    Case Else
        'SQL_NG
        If apDBResult_Hanseihin.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afGetFDBUseFlag(ByVal vlngKigyoCd, ByRef rblnUseFDB)
'************************************************************************
'*  関数名      : Function afGetFDBUseFlag
'*  機能概要    : FDB使用有無（企業単位）の取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByRef rblnUseFDB     : FDB使用ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetFDBUseFlag = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [食の安心情報ｻｰﾋﾞｽ使用区分]"
    xSql = xSql & " FROM [M_企業修正] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFDBUseFlag(makeKouteihyo_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnUseFDB     = CLng(xDBResult.RecordTbl(0,0))
        afGetFDBUseFlag = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputSqlLogError_Param("afGetFDBUseFlag(makeKouteihyo_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Call csOutputLogDebug("afGetFDBUseFlag(makeKouteihyo_vbs.asp)", "M_企業修正【NOTFOUND】", agblnDebugMode)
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

Function afCheckChyohyoKoumokuExists(ByVal vstrTargetChohyoKoumokuId)
'************************************************************************
'*  関数名      : afCheckChyohyoKoumokuExists
'*  機能概要    : 帳票項目IDの有無を確認
'*  引数        : vstrTargetChohyoKoumokuId :対象帳票項目ID
'*  戻り値      : True:有り、False:無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xIdx

    afCheckChyohyoKoumokuExists = False

    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx) = vstrTargetChohyoKoumokuId Then
            afCheckChyohyoKoumokuExists = True
            Exit For
        End If
    Next
End Function

Function afSetErrorCodeByResultCode(ByVal vlngResultCode, ByVal vlngSetErrorCode)
'************************************************************************
'*  関数名      : afSetErrorCodeByResultCode
'*  機能概要    : エラーコード設定処理
'*  引数        : vlngResultCode   : aplngResultCode値
'*              : vlngSetErrorCode : 指定するエラーコード値
'*  戻り値      : aplngResultCodeがNG値の場合はその値、でなければ引数指定のエラーコードを返す
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    dim xlngReturnCode
    Select Case vlngResultCode
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG
            xlngReturnCode = vlngResultCode
        Case Else
            xlngReturnCode = vlngSetErrorCode
    End Select
    afSetErrorCodeByResultCode = xlngReturnCode 

End Function

%>


