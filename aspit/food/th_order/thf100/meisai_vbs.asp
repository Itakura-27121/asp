<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理、仕入先グループセレクト追加対応、部門選択対応 by 吉村
'*              : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xarrNormalHacchuMethod()   '通常発注方法(H_発注方法管理F等のデータ)
    Dim xblnExists
    Dim xTemp
    
    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    
    '--------------------------------------------------
    '前画面からの引継ぎ値チェック処理
    '--------------------------------------------------
    If Request("hidSenimoto") <> "" Then
        '発注条件設定画面・発注入力から遷移時、リストの値が空で送られていないか？
        '店舗/部門/科目/発注分類
        '※発注入力→発注状況一覧の場合は発注分類=""なので、発注条件設定画面からの遷移時のみ発注分類=""をエラーとする
        If (Trim(Session("Wk_ComType")) = CON_HONBU And Trim(Request("hidTenpoCD")) = "") Or _
            Trim(Request("hidBumonCD")) = "" Or _
            Trim(Request("hidShiteiKamokuCD")) = "" Or _
            (Trim(Request("hidHatchuBunruiCD")) = "" And Request("hidSenimoto") = "THF010") Then
            Call csOutputLogTxt(err.number, "asInitialize_Meisai(meisai_vbs.asp):" & err.Description & " hidTenpoCD=" & Request("hidTenpoCD") & " hidBumonCD=" & Request("hidBumonCD") & _
                                            " hidShiteiKamokuCD=" & Request("hidShiteiKamokuCD") & " hidHatchuBunruiCD=" & Request("hidHatchuBunruiCD"), "Error", apstrLogName)
            Exit Sub
        End If
    End If
    
    
    '--------------------------------------------------
    '起点日の取得
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        apintDefault_ErrCd = 1
        Exit Sub
    End If
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngInitialSearchMode = P_CON_INITIAL_SEARCH_MODE_DEFAULT
    If Request("hidSenimoto") <> "" Then
        '◆発注条件設定画面から遷移時、引継値を変数にセット
        apintReqTenpoCd                             = CLng(Request("hidTenpoCD"))                           '店舗CD
        apstrReqTenpoMeisho                         = CStr(Request("hidTenpoMeisho"))                       '店舗名称
        apintReqBumonCd                             = CLng(Request("hidBumonCD"))                           '部門CD
        apintReqBumonCdChangedFlg                   = CLng(Request("hidBumonCDChangedFlg"))                 '部門CD変更フラグ
        apintReqZenBumonFlag                        = CLng(Request("hidZenBumonFlag"))                      '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(Request("hidHatchuBunruiShubetsu"))              '発注分類種別
        apstrReqHatchuBunruiCD                      = CStr(Request("hidHatchuBunruiCD"))                    '発注分類CD
        apintReqZenshuJissekiHyojiKubun             = CLng(Request("hidZenshuJissekiHyojiKubun"))           '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(Request("hidJidoHyojiKubun"))                    '自動表示区分
        apintReqHyojijun                            = CLng(Request("hidHyojiJun"))                          '表示順
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(Request("hidKensakuHyojiKubun_HatchuBunrui"))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(Request("hidKensakuHyojiKubun_Shiiresaki"))      '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(Request("hidKensakuHyojiKubun_HaisoPattern"))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(Request("hidKensakuHyojiKubun_Daibunrui"))       '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(Request("hidKensakuHyojiKubun_Chubunrui"))       '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(Request("hidKensakuHyojiKubun_ShokuzaiCD"))      '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(Request("hidKensakuHyojiKubun_ShokuzaiMeisho"))  '表示検索項目_食材名称
        apstrReqHatchuSoteibi                       = CStr(Request("hidHatchuSoteibi"))                     '発注想定日
        apintReqShiteiKamokuCD                      = CLng(Request("hidShiteiKamokuCD"))                    '指定科目CD
        '指定科目名称
        If apintReqShiteiKamokuCD <> 0 Then
            apstrReqShiteiKamokuMeisho              = Request("hidShiteiKamokuMeisho")
        Else
            apstrReqShiteiKamokuMeisho              = ""
        End If
        
    Else
        '◆店舗ログイン時 かつ メニューから直接起動時
        '通常発注方法データを取得
        If Not afGetH_HatchuHohoKanri(xarrNormalHacchuMethod) Then
            Exit Sub
        End If
        '変数に設定
        apintReqTenpoCd                             = CLng(Session("Wk_BrcCd"))             '店舗CD
        apstrReqTenpoMeisho                         = CStr(xarrNormalHacchuMethod( 0,0))    '店舗名称
        apintReqBumonCd                             = CLng(xarrNormalHacchuMethod( 1,0))    '部門CD
        apintReqBumonCdChangedFlg                   = 0                                     '部門CD変更フラグ
        apintReqZenBumonFlag                        = CLng(xarrNormalHacchuMethod( 2,0))    '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(xarrNormalHacchuMethod( 3,0))    '発注分類種別
        apstrReqHatchuBunruiCD                      = CStr(xarrNormalHacchuMethod( 4,0))    '発注分類CD
        apintReqZenshuJissekiHyojiKubun             = CLng(xarrNormalHacchuMethod( 5,0))    '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(xarrNormalHacchuMethod( 6,0))    '自動表示区分
        apintReqHyojijun                            = CLng(xarrNormalHacchuMethod( 7,0))    '表示順
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(xarrNormalHacchuMethod( 8,0))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(xarrNormalHacchuMethod( 9,0))    '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(xarrNormalHacchuMethod(10,0))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(xarrNormalHacchuMethod(11,0))    '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(xarrNormalHacchuMethod(12,0))    '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(xarrNormalHacchuMethod(13,0))    '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(xarrNormalHacchuMethod(14,0))    '表示検索項目_食材名称
        apstrReqHatchuSoteibi                       = ""                                    '発注想定日
        apintReqShiteiKamokuCD                      = 0                                     '指定科目CD
        apstrReqShiteiKamokuMeisho                  = ""                                    '指定科目名称
        
    End If
    
    
    '--------------------------------------------------
    '発注日切替時刻・発注日・発注想定日を設定
    '--------------------------------------------------
    '・[M_ｺﾝﾄﾛｰﾙ]から発注日切替時刻を取得
    If Not afGetHachuChangeTime(apstrHachubiChangeTime) Then
        Exit Sub
    End If
    
    '・発注日を取得
    apstrNowDate = cfSetDatetime()
    If Mid(apstrNowDate, 12, 5) <= apstrHachubiChangeTime Then
        'システム時刻 ≦ "04:00"→前日
        apstrHachubi = cfFormatDateYMD(DateAdd("d", -1, CDate(apstrNowDate)))
    Else
        'システム時刻 ＞ "04:00"→当日
        apstrHachubi = Left(apstrNowDate,10)
    End If
    
    '・発注想定日を取得
    If apstrReqHatchuSoteibi = "" Then
        '発注想定日が空の場合、発注日をセット
        apstrReqHatchuSoteibi = apstrHachubi
    End If
    
    
    '--------------------------------------------------
    '発注入力から戻ってきた場合
    '--------------------------------------------------
    If Request("hidSenimoto") = "THF020" And Request("hidBackInfo") <> "" Then
        apPageMoveUtil.SetStringPageInfo(Request("hidBackInfo"))
        If apstrReqHatchuSoteibi = apPageMoveUtil.GetItem("strHacchuSouteiDate") Then
            If afValidateExistWorkData(apPageMoveUtil.GetItem("strWorkCreateDate")) Then
                '発注想定日が変わっておらず、作成済みワークが存在
                aplngInitialSearchMode = P_CON_INITIAL_SEARCH_MODE_FROM_THF020
                apintReqBumonCd = apPageMoveUtil.GetLng("hidBumonCD", apintReqBumonCd)
                aplngRcdNumber  = apPageMoveUtil.GetLng("lngRcdNumber", 0)
                aplngPageHoukou = apPageMoveUtil.GetLng("lngPageHoukou", 0)
                aplngDisplayCount = apPageMoveUtil.GetLng("lngDisplayCount", 10)
                aplngPageHoukou = 1
                aplngRcdNumber = aplngRcdNumber - aplngDisplayCount
            End If
        End If
    End If
    
    
    '--------------------------------------------------
    '部門表示判定
    '--------------------------------------------------
    If apintReqZenBumonFlag = 1 And apintReqBumonCd = 0 Then
        apblnBumonIsEditable = False    '"全部門"とラベル表示
    Else
        apblnBumonIsEditable = True
        If apintReqBumonCd > 0 Then
            '部門存在チェック
            If Not afIsExistsBumon(apintReqBumonCd, xblnExists) Then
                Exit Sub
            End If
            If Not xblnExists Then
                apintReqBumonCd = 0
            End If
        End If
    End If
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '仕入先リストの存在チェック
    If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL, "", apintReqTenpoCd, apstrReqHatchuSoteibi, apblnConst_DebugMode) Then
        apintDefault_ErrCd = 4
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    '表示制御関連の値取得
    '--------------------------------------------------
    '・発注条件設定ボタンの表示可否の取得
    If Not afGetShowCmdOrderConditionSetting(apblnShowCmdOrderConditionSetting) Then
        Exit Sub
    End If
    
    '・仕入先グループセレクトの表示可否の取得
    apblnShowHacchuShiiresakiGroup = cfIsExistHacchuShiiresakiGroupList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintReqTenpoCd, apblnConst_DebugMode)
    
    '・追加配送関連項目画面説明の表示可否の取得
    If Not afGetShowTuikaHaisouDesc(apblnShowTuikaHaisouDesc) Then
        Exit Sub
    End If
    
    apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub



'************************************************************************
'*  関数名      : afGetH_HatchuHohoKanri
'*  機能概要    : 通常発注方法データを取得
'*  引数        : ByRef rH_HatchuHohoKanri()：通常発注方法データ格納用配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.11.25 通常発注方法の取得を修正 by 吉村
'************************************************************************
Function afGetH_HatchuHohoKanri(ByRef rH_HatchuHohoKanri())
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    
    afGetH_HatchuHohoKanri = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [M_店舗].[店舗名称]"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[規定部門CD], 0) AS 規定部門CD"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[部門別入力区分], 0) AS 部門別入力区分"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[既定発注分類種別], 0) AS 既定発注分類種別"
    '規定発注分類は画面に無いから空文字固定
    xSql = xSql & ",'' AS 規定発注分類"
    '規定前週実績表示区分～食材名称表示区分は、発注基本設定で『発注条件設定画面での以下項目の設定変更を許可する』になっているかどうかを参照
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[前週実績表示]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[規定発注区分], 0)"
    xSql = xSql & " END"
    xSql = xSql & " AS 規定前週実績表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[明細自動表示]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[初期表示], 0)"
    xSql = xSql & " END"
    xSql = xSql & " AS 規定自動表示区分"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[既定表示順], 0) AS 規定表示順"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_発注分類]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_発注分類], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 発注分類表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_仕入先]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_仕入先], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 仕入先表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_配送ﾊﾟﾀｰﾝ]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_配送ﾊﾟﾀｰﾝ], 0)"
    xSql = xSql & " END"
    xSql = xSql & " AS 配送ﾊﾟﾀｰﾝ表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_食材大分類]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_食材大分類], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 食材大分類表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_食材中分類]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_食材中分類], 0)"
    xSql = xSql & " END"
    xSql = xSql & " AS 食材中分類表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_食材ｺｰﾄﾞ]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_食材ｺｰﾄﾞ], 0)"
    xSql = xSql & " END"
    xSql = xSql & " AS 食材コード表示区分"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[表示検索項目_食材名称]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[表示検索項目_食材名称], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 食材名称表示区分"
    
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " LEFT JOIN [H_発注方法管理F] WITH(NOLOCK)"
    xSql = xSql & " ON [H_発注方法管理F].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [H_発注方法管理F].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND [H_発注方法管理F].[設定ﾕｰｻﾞID] IN ('', ?)" '[設定ﾕｰｻﾞID]=''は古いデータに存在
    Call xParameterList.AddVarchar((Session("LogonID")), 8)     'ﾕｰｻﾞID
    xSql = xSql & " LEFT JOIN [M_発注分類制御_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類制御_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = [H_発注方法管理F].[規定発注分類]"
    xSql = xSql & " AND [H_発注方法管理F].[既定発注分類種別] = 0"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [H_発注方法管理F].[設定ﾕｰｻﾞID] DESC"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)   '店舗CD
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rH_HatchuHohoKanri, "afGetH_HatchuHohoKanri(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetH_HatchuHohoKanri = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Call csOutputLogTxt(Err.Number, "afGetH_HatchuHohoKanri(meisai_vbs.asp)" & ":" & Err.Description & ":DATA_NONE", "Error", apstrLogName)
        afGetH_HatchuHohoKanri = false
        exit function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        afGetH_HatchuHohoKanri = false
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function



Function afIsExistsBumon(ByVal vlngBumonCd, ByRef rblnExists)
'************************************************************************
'*  関数名      : Function afIsExistsBumon
'*  機能概要    : 部門存在チェック処理
'*  引数        : ByVal vlngBumonCd : 部門CD（※0指定あり）(IN)
'*              : ByRef rblnExists  : 存在有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 廃止したafCheckBumonと差し替えで作成
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afIsExistsBumon = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)   '店舗CD…Numeric(4, 0)
    If vlngBumonCd > 0 Then
        xSql = xSql & " AND [部門CD] = ?"
        Call xParameterList.AddNumeric(vlngBumonCd, 4, 0)         '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND ISNULL([終了日付], '9999/99/99') >= CONVERT(VARCHAR, GETDATE(), 111)"
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistsBumon(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rblnExists      = True
    Case SQL_DATA_NONE
        rblnExists      = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afIsExistsBumon = True
    
End Function


Function afGetHachuChangeTime(ByRef rstrHachubiChangeTime)
'************************************************************************
'*  関数名      : afGetHachuChangeTime
'*  機能概要    : 発注日切替時刻を取得
'*  引数        : ByRef rstrHachubiChangeTime : 発注日切替時刻(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 不要変数の削除など by 吉村
'************************************************************************
    Dim xSql
    Dim xResultCode
    
    afGetHachuChangeTime = False
    
    xSql = "SELECT [発注日切替時間] FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, rstrHachubiChangeTime, "afGetHachuChangeTime(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rstrHachubiChangeTime = CStr(rstrHachubiChangeTime)
        afGetHachuChangeTime = True
    Case Else
        'SQL_DATA_NONE,SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
    
End Function


Function afValidateExistWorkData(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afValidateExistWorkData
'*  機能概要    : 作成済みワークの存在チェック
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時発注条件設定ボタンの表示可否(OUT)
'*  戻り値      : True:存在する、False:存在しない（エラーはレアケースとみなす）
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*             : Rev 21.8.11   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistWorkData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [WH_発注状況一覧2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID, nvarchar(60)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afValidateExistWorkData = True
    Case Else
        afValidateExistWorkData = False
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetShowCmdOrderConditionSetting(ByRef rblnShowCmdOrderConditionSetting)
'************************************************************************
'*  関数名      : Function afGetShowCmdOrderConditionSetting
'*  機能概要    : 発注条件設定ボタンの表示可否の取得処理
'*  引数        : ByRef rblnShowCmdOrderConditionSetting  : 発注条件設定ボタンの表示可否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afGetM_MishiyoPGMenu
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 不要変数の削除など by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShowCmdOrderConditionSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [M_未使用PGﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [ﾕｰｻﾞID] = ?"
    If Right(SESSION("PROCID"), 1) = "p" Then
        xSql = xSql & " AND [LinkURL] = '../th_order/thf01p/default.asp'"
    Else
        xSql = xSql & " AND [LinkURL] = '../th_order/thf010/default.asp'"
    End If
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD…Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID…Varchar(8)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetShowCmdOrderConditionSetting(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '発注条件設定ボタンの表示不可
        rblnShowCmdOrderConditionSetting      = False
    Case SQL_DATA_NONE
        '発注条件設定ボタンの表示可
        rblnShowCmdOrderConditionSetting      = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShowCmdOrderConditionSetting = True
    
End Function


Function afGetShowTuikaHaisouDesc(ByRef rblnShowTuikaHaisouDesc)
'************************************************************************
'*  関数名      : Function afGetShowTuikaHaisouDesc
'*  機能概要    : 明細の画面説明レイヤーの追加配送関連項目画面説明の表示可否の取得処理
'*  引数        : ByRef rblnShowTuikaHaisouDesc  : 追加配送関連項目画面説明の表示可否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afGetTuikaHaisoDescriptionFlg
'*              : 配送部門が存在する OR [M_取引設定].[追加配送区分] = 1の仕入先が存在する
'*              : →追加配送関連項目を表示する
'*  更新履歴    : Rev 14.11.7  新規作成 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 不要変数の削除など by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShowTuikaHaisouDesc = False
    
    Set xParameterList = New ParameterList
    'SQL文(配送部門の存在チェック)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗区分] = 2"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD…Numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetShowTuikaHaisouDesc(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '追加配送関連項目表示可
        rblnShowTuikaHaisouDesc = True
        afGetShowTuikaHaisouDesc = True
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '次の判定へ
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(配送部門の存在チェック)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [M_取引設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [追加配送区分] = 1"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD…Numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetShowTuikaHaisouDesc(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '追加配送関連項目表示可
        rblnShowTuikaHaisouDesc = True
    Case SQL_DATA_NONE
        '追加配送関連項目表示不可
        rblnShowTuikaHaisouDesc = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShowTuikaHaisouDesc = True
    
End Function
%>
