<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14. 8.29  商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              : Rev 17.1.17  発注合計金額（明細）が計算されない不具合対応 by 高木
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 19.6.18  No.19_007  イートアンド新受発注対応 by 松尾
'*              : Rev 21.9.3   No.261 発注支援機能の強化（s-1122） by 鈴木
'*              : Rev 22.4.7   No.321 発注支援機能の強化（s-1149） by 川上
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 23.6.9   V2A9-449 スマホで発注画面が開かない（help-6953） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Call csCollectOperationLog("初期表示")
	'--------------------------------------------------
	'発注基本マスタ情報を取得
	'--------------------------------------------------
    If Not afGetM_HatchuControl() Then
        Exit Sub
    End If
    
	'--------------------------------------------------
	'起動方法により、初期値をセット
	'--------------------------------------------------
	If Not afSetRequestValue() Then
		Exit Sub
	End If

	'--------------------------------------------------
	'アクションログ出力(画面起動)
	'--------------------------------------------------
    Call asPutUserActionLog_Start(Request("hidSenimoto"),apintReqTenpoCd,apintReqBumonCd,apintReqShiteiKamokuCD,apstrReqHatchuSoteibi)

	'--------------------------------------------------
	'発注処理が可能かチェック
	'--------------------------------------------------
    '科目指定ありの全部門発注で、かつ、科目変換ﾏｽﾀにﾃﾞｰﾀが存在する場合、発注入力不可とする
    If Not afCheckM_KamokuHenkanSettei() Then
        Exit Sub
    End If

	'--------------------------------------------------
	'検索部に表示するデータを取得
	'--------------------------------------------------
    '表示用の発注想定日　（yyyy年mm月dd日（曜日） 形式に）
    Call asSetHatchuSoteibiForDisplay()
	
    '表示用の表示順を取得
	If Not afGetHyojijunMeisho() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'発注支援機能を使用するかを判断
	'--------------------------------------------------
	If Not afGetHatchuSupportFlag() Then
		Exit Sub
	End If
	If apUseHatchuSupportFlag And apintHacchuSupportUriageShukkoMishoriKamiKubun = 1 Then
		'発注支援機能を使用し、発注支援売上出庫未処理加味有無＝1の場合、対象があればレシピ展開
		If Not afExpandRecipe() Then
			Exit Sub
		End If
	End If

	'--------------------------------------------------
	'アスピットメニュー選択のデータより、発注状況一覧・発注条件設定ボタンの表示可非を判断
	'--------------------------------------------------
	If Not afGetM_MishiyoPGMenu() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'--------------------------------------------------
	'リスト内データの存在チェック
	'--------------------------------------------------
    '発注分類リストの存在チェック
    If Not cfIsExistHacchuBunruiHacchuList_Param(apintReqTenpoCd, apintReqBumonCd,apintReqHaisoKubun,aplngReqShiiresakiCD,0,apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA
		Exit Sub
	End If

    '発注状況一覧の「○」or「☆」から遷移時は仕入先はラベル表示
    If Not afIsTransitionFromTHF100_Circle Then
	    '仕入先リストの存在チェック
	    If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL,apstrReqWorkCreateDateTime_THF100,apintReqTenpoCd,apstrReqHatchuSoteibi,apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA
		    Exit Sub
	    End If
	End If

	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA
		Exit Sub
	End If
	
	If apUseHatchuSupportFlag Then
	    '発注点数量パターンの取得
	    If Not afGetHatchuAmountPatternDataList(aparrHatchuAmountPatternTbl, apintHatchuAmountPatternCnt, apintHatchuAmountPatternKubun) Then
		    Exit Sub
	    End If
	    
	    '最終棚卸日と発注棚卸差異日数の取得
        If apintHatchuSupportCalculateKubun = 0 Then
            '発注支援計算区分 = 0（棚卸数参照）のとき
	        If Not afGetHatchuTanaoroshiDifference(apstrTanaoroshiDate, apintHatchuTanaoroshiDifDayCnt_Master, apintHatchuTanaoroshiDifDayCnt_Fact) Then
		        Exit Sub
		    End If
	    Else
            '発注支援計算区分 = 1（在庫数参照）のとき
            If Not afGetUriageShukkoDate(apstrUriageShukkoDate) Then
                Exit Sub
            End If
        End If
	End If
	
	

	'--------------------------------------------------
	'サーバーの時刻を取得
	'--------------------------------------------------
    If Not afGetCurrentTime(apstrCurrentTime) Then
        Exit Sub
    End If

	'--------------------------------------------------
	'抽出最大件数を取得
	'--------------------------------------------------
    If Not afGetM_HatchuHyojiKensu() Then
        Exit Sub
    End If

	'--------------------------------------------------
	'FC区分を取得
	'--------------------------------------------------    
    If Not afGet_FcKubun() Then
        Exit Sub
    End If
    
	'--------------------------------------------------
	'店舗表示順を取得
	'--------------------------------------------------    
    If Not afGetTenpoIdx(apTenpoIdx) Then
        Exit Sub
    End If

    
	apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

Function afGetM_HatchuControl()
'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
    Dim xResultCode
	
    afGetM_HatchuControl = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CASE M.食材中分類表示 WHEN 0 THEN 'False' ELSE 'True' END AS 食材中分類表示フラグ "
    xSql = xSql & "      , ｿﾌﾒﾘ使用ﾌﾗｸﾞ "
    xSql = xSql & "      ,[発注分類表示制御使用ﾌﾗｸﾞ_部門]"
    xSql = xSql & "      ,[発注分類表示制御使用ﾌﾗｸﾞ_仕入先]"
    xSql = xSql & "FROM M_発注ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_HatchuControl(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xTempTable(1,0) = "0" Then
            apShokuzaiChubunruiDisplayFlag = CBool(xTempTable(0,0))
            aplngHacchuBunruiCtrl_Bumon = CLng(xTempTable(2,0))
            aplngHacchuBunruiCtrl_Shiiresaki = CLng(xTempTable(3,0))
		    afGetM_HatchuControl = True
            apblnSoftMeritUseFlg = False
        Else
            apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT
            apblnSoftMeritUseFlg = True
        End If
    Case SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afSetRequestValue
'*  機能概要    : 引き継ぎ値を変数にセットする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              : Rev 17.1.26  No.16_055 通常発注方法取得時の条件について修正 by 藤本
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加 by 吉村
'************************************************************************
Function afSetRequestValue()
    '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 かつ メニューから直接起動時、発注方法管理データを取得
    '※引継．店舗ｺｰﾄﾞが入っているか否かで判断。
    '◆ﾊﾟﾀｰﾝ2：発注条件設定画面から遷移時、引継値を変数にセット
    '◆ﾊﾟﾀｰﾝ3：発注状況一覧の「○」or「☆」リンクから遷移時、引継値を変数にセット
	'◆ﾊﾟﾀｰﾝ4：発注状況一覧の「入力」ボタンから遷移時、引継値を変数にセット
    Dim xH_HatchuHohoKanri()

    afSetRequestValue = False
    
    '即受追加発注区分の初期値セット（ﾊﾟﾀｰﾝ3で「☆」から遷移時以外は通常発注）
    apintReqTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL
    '発注支援機能で使用する変数の初期値セット
    apstrTanaoroshiDate = ""
    apintHatchuAmountPatternKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_NONE
    apintHatchuTanaoroshiDifDayCnt_Master = 0
    apintHatchuTanaoroshiDifDayCnt_Fact   = 0    

    If afIsTransitionFromMenu() Then
        '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 かつ メニューから直接起動時
        apintReqTenpoCd                             = CLng(Session("Wk_BrcCd"))         '店舗コード
        '通常発注方法データを取得
        If Not afGetH_HatchuHohoKanri(xH_HatchuHohoKanri) Then
            Exit Function
        End If
        apstrReqTenpoMeisho                         = xH_HatchuHohoKanri(0,0)           '店舗名称
        apintReqBumonCd                             = CLng(xH_HatchuHohoKanri( 1,0))    '部門コード
        apintReqBumonCdChangedFlg                   = 0                                 '部門コード変更フラグ
        apintReqZenBumonFlag                        = CLng(xH_HatchuHohoKanri( 2,0))    '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(xH_HatchuHohoKanri( 3,0))    '発注分類種別
        apintReqHatchuBunruiCD                      = CStr(xH_HatchuHohoKanri( 4,0))    '発注分類コード
        apintReqZenshuJissekiHyojiKubun             = CLng(xH_HatchuHohoKanri( 5,0))    '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(xH_HatchuHohoKanri( 6,0))    '自動表示区分
        apintReqHyojijun                            = CLng(xH_HatchuHohoKanri( 7,0))    '表示順
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(xH_HatchuHohoKanri( 8,0))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(xH_HatchuHohoKanri( 9,0))    '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(xH_HatchuHohoKanri(10,0))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(xH_HatchuHohoKanri(11,0))    '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(xH_HatchuHohoKanri(12,0))    '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(xH_HatchuHohoKanri(13,0))    '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(xH_HatchuHohoKanri(14,0))    '表示検索項目_食材名称
        apintReqShiteiKamokuCD                      = 0                                 '指定科目CD

        '発注想定日セット
        Dim xObjVbs_Order
        Set xObjVbs_Order = New vbs_order_cpt
        Call xObjVbs_Order.SetRequiredItem(apstrLogName,apblnConst_DebugMode)
        apstrReqHatchuSoteibi = xObjVbs_Order.cfGetHatchuSoteibi()
        If apstrReqHatchuSoteibi = "" Then
            apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
            Exit Function
        End If
        Set xObjVbs_Order = Nothing

    ElseIf afIsTransitionFromTHF010() Then
        '◆ﾊﾟﾀｰﾝ2：発注条件設定画面から遷移時、引継値を変数にセット
        '○リストの値が空で送られていないかチェック(始)
        '店舗
        If Trim(Session("Wk_ComType")) = CON_HONBU Then
	        If Trim(Request("hidTenpoCD")) = "" Then
	        	Call csOutputLogTxt(err.number, "afSetRequestValue(meisai_vbs.asp):" & err.Description & " hidTenpoCD=" & Request("hidTenpoCD") & " hidBumonCD=" & Request("hidBumonCD") & " hidShiteiKamokuCD=" & Request("hidShiteiKamokuCD") & " hidHatchuBunruiCD=" & Request("hidHatchuBunruiCD"), "Error", apstrLogName)
	            Exit Function
	        End If
        End If
        '部門/科目/発注分類
        If Trim(Request("hidBumonCD")) = "" or Trim(Request("hidShiteiKamokuCD")) = "" or Trim(Request("hidHatchuBunruiCD")) = "" Then
        	Call csOutputLogTxt(err.number, "afSetRequestValue(meisai_vbs.asp):" & err.Description & " hidTenpoCD=" & Request("hidTenpoCD") & " hidBumonCD=" & Request("hidBumonCD") & " hidShiteiKamokuCD=" & Request("hidShiteiKamokuCD") & " hidHatchuBunruiCD=" & Request("hidHatchuBunruiCD"), "Error", apstrLogName)
            Exit Function
        End If
        '○リストの値が空で送られていないかチェック(終)
        
        apintReqTenpoCd                             = CLng(Request("hidTenpoCD"))                           '店舗コード
        apstrReqTenpoMeisho                         = Request("hidTenpoMeisho")                             '店舗名称
        apintReqBumonCd                             = CLng(Request("hidBumonCD"))                           '部門コード
        apintReqBumonCdChangedFlg                   = 0                                                     '部門コード変更フラグ
        apstrReqBumonMeisho                         = Request("hidBumonMeisho")                             '部門名称
        apintReqZenBumonFlag                        = CLng(Request("hidZenBumonFlag"))                      '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(Request("hidHatchuBunruiShubetsu"))              '発注分類種別
        apintReqHatchuBunruiCD                      = Request("hidHatchuBunruiCD")                          '発注分類コード
        apintReqZenshuJissekiHyojiKubun             = CLng(Request("hidZenshuJissekiHyojiKubun"))           '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(Request("hidJidoHyojiKubun"))                    '自動表示区分
        apintReqHyojijun                            = CLng(Request("hidHyojiJun"))                          '表示順
        apstrReqHatchuSoteibi                       = Request("hidHatchuSoteibi")                           '発注想定日
        apintReqShiteiKamokuCD                      = CLng(Request("hidShiteiKamokuCD"))                    '指定科目CD
        apstrReqShiteiKamokuMeisho                  = Request("hidShiteiKamokuMeisho")                      '指定科目名称
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(Request("hidKensakuHyojiKubun_HatchuBunrui"))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(Request("hidKensakuHyojiKubun_Shiiresaki"))      '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(Request("hidKensakuHyojiKubun_HaisoPattern"))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(Request("hidKensakuHyojiKubun_Daibunrui"))       '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(Request("hidKensakuHyojiKubun_Chubunrui"))       '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(Request("hidKensakuHyojiKubun_ShokuzaiCD"))      '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(Request("hidKensakuHyojiKubun_ShokuzaiMeisho"))  '表示検索項目_食材名称
    ElseIf afIsTransitionFromTHF100_Circle() Then
        '◆ﾊﾟﾀｰﾝ3：発注状況一覧の「○」or「☆」リンクから遷移時、引継値を変数にセット
        apintReqTenpoCd                             = CLng(Request("hidTenpoCD"))                           '店舗コード
        apstrReqTenpoMeisho                         = Request("hidTenpoMeisho")                             '店舗名称
        apintReqBumonCd                             = afTryCLng(Request("hidBumonCD"), 0)                   '部門コード
        apintReqBumonCdChangedFlg                   = CLng(Request("hidBumonCDChangedFlg"))                 '部門コード変更フラグ
        apstrReqBumonMeisho                         = Request("hidBumonMeisho")                             '部門名称
        apintReqZenBumonFlag                        = CLng(Request("hidZenBumonFlag"))                      '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(Request("hidHatchuBunruiShubetsu"))              '発注分類種別
        apintReqHatchuBunruiCD                      = Request("hidHatchuBunruiCD")                          '発注分類コード
        apintReqZenshuJissekiHyojiKubun             = CLng(Request("hidZenshuJissekiHyojiKubun"))           '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(Request("hidJidoHyojiKubun"))                    '自動表示区分
        apintReqHyojijun                            = CLng(Request("hidHyojiJun"))                          '表示順
        apstrReqHatchuSoteibi                       = Request("hidHatchuSoteibi")                           '発注想定日
        apintReqShiteiKamokuCD                      = CLng(Request("hidShiteiKamokuCD"))                    '指定科目CD
        apstrReqShiteiKamokuMeisho                  = Request("hidShiteiKamokuMeisho")                      '指定科目名称
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(Request("hidKensakuHyojiKubun_HatchuBunrui"))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(Request("hidKensakuHyojiKubun_Shiiresaki"))      '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(Request("hidKensakuHyojiKubun_HaisoPattern"))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(Request("hidKensakuHyojiKubun_Daibunrui"))       '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(Request("hidKensakuHyojiKubun_Chubunrui"))       '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(Request("hidKensakuHyojiKubun_ShokuzaiCD"))      '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(Request("hidKensakuHyojiKubun_ShokuzaiMeisho"))  '表示検索項目_食材名称
        apstrReqNohimbi                             = Request("hidNohimbi")                                 '納品日
        apintReqHaisoKubun                          = CLng(Request("hidHaisoKubun"))                        '配送区分
        aplngReqShiiresakiCD                        = CLng(Request("hidShiiresakiCD"))                      '仕入先CD
        aplngReqShiiresakiMeisho                    = Request("hidShiiresakiMeisho")                        '仕入先名称
        apintReqHaisoPatternCD                      = CLng(Request("hidHaisoPatternCD"))                    '配送パターンCD
        apintReqHaisoPatternMeisho                  = Request("hidHaisoPatternMeisho")                      '配送パターン名称
        apintReqTuikaHatchuKubun                    = CLng(Request("hidTuikaHaisoKubun"))                   '即受追加発注区分
        apstrReqWorkCreateDateTime_THF100           = Request("hidWorkCreateDateTime_THF100")               'WH_発注状況一覧2014の作成日時
        apstrReqBackInfo                            = Request("hidBackInfo")                                '発注状況一覧からの遷移用
        apstrReqSenniMoto_Start                     = Request("hidSenimoto_Start")                          '遷移元のさらに遷移元(遷移スタート)
        '発注状況一覧の部門セレクトが変更されていない場合 かつ 遷移元のスタートが発注条件設定以外からの遷移の場合 のみ
        If apintReqBumonCdChangedFlg <> 1 And apstrReqSenniMoto_Start <> "THF010" Then
            '通常発注方法データを取得
            If Not afGetH_HatchuHohoKanri(xH_HatchuHohoKanri) Then
                Exit Function
            End If
            apstrHacchuBunruiCdInitValue_Second         = CStr(xH_HatchuHohoKanri( 4,0))    '発注分類コード
        End If
    ElseIf afIsTransitionFromTHF100_Input() Then
        '◆ﾊﾟﾀｰﾝ4：発注状況一覧の「入力」ボタンから遷移時、引継値を変数にセット
        apintReqTenpoCd                             = CLng(Request("hidTenpoCD"))                           '店舗コード
        apstrReqTenpoMeisho                         = Request("hidTenpoMeisho")                             '店舗名称
        apintReqBumonCd                             = CLng(Request("hidBumonCD"))                           '部門コード
        apintReqBumonCdChangedFlg                   = CLng(Request("hidBumonCDChangedFlg"))                 '部門コード変更フラグ
        apstrReqBumonMeisho                         = Request("hidBumonMeisho")                             '部門名称
        apintReqZenBumonFlag                        = CLng(Request("hidZenBumonFlag"))                      '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(Request("hidHatchuBunruiShubetsu"))              '発注分類種別
        apintReqHatchuBunruiCD                      = Request("hidHatchuBunruiCD")                          '発注分類コード
        apintReqZenshuJissekiHyojiKubun             = CLng(Request("hidZenshuJissekiHyojiKubun"))           '前週実績表示区分
        apintReqJidoHyojiKubun                      = CLng(Request("hidJidoHyojiKubun"))                    '自動表示区分
        apintReqHyojijun                            = CLng(Request("hidHyojiJun"))                          '表示順
        apstrReqHatchuSoteibi                       = Request("hidHatchuSoteibi")                           '発注想定日
        apintReqShiteiKamokuCD                      = CLng(Request("hidShiteiKamokuCD"))                    '指定科目CD
        apstrReqShiteiKamokuMeisho                  = Request("hidShiteiKamokuMeisho")                      '指定科目名称
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(Request("hidKensakuHyojiKubun_HatchuBunrui"))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(Request("hidKensakuHyojiKubun_Shiiresaki"))      '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(Request("hidKensakuHyojiKubun_HaisoPattern"))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(Request("hidKensakuHyojiKubun_Daibunrui"))       '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(Request("hidKensakuHyojiKubun_Chubunrui"))       '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(Request("hidKensakuHyojiKubun_ShokuzaiCD"))      '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(Request("hidKensakuHyojiKubun_ShokuzaiMeisho"))  '表示検索項目_食材名称
        apstrReqWorkCreateDateTime_THF100           = Request("hidWorkCreateDateTime_THF100")               'WH_発注状況一覧2014の作成日時
        apstrReqBackInfo                            = Request("hidBackInfo")                                '発注状況一覧からの遷移用
        apstrReqSenniMoto_Start                     = Request("hidSenimoto_Start")                          '遷移元のさらに遷移元(遷移スタート)
        '発注状況一覧の部門セレクトが変更されていない場合 かつ 遷移元のスタートが発注条件設定以外からの遷移の場合 のみ
        If apintReqBumonCdChangedFlg <> 1 And apstrReqSenniMoto_Start <> "THF010" Then
            '通常発注方法データを取得
            If Not afGetH_HatchuHohoKanri(xH_HatchuHohoKanri) Then
                Exit Function
            End If
            apstrHacchuBunruiCdInitValue_Second         = CStr(xH_HatchuHohoKanri( 4,0))    '発注分類コード
        End If
    End If
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    '・店舗コードが不正値の場合はパラメータ不足エラーとする。
    If IsEmpty(apintReqTenpoCd) Or Not IsNumeric(apintReqTenpoCd) Then
        Call asErrorLogForParameterShortness("asMain(meisai_vbs.asp)", "apintReqTenpoCd is wrong :" & apintReqTenpoCd, apstrLogName)
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS
        Exit Function
    End If
    '・表示順CDが不正値の場合はパラメータ不足エラーとする。
    If IsEmpty(apintReqHyojijun) Or Not IsNumeric(apintReqHyojijun) Then
        Call asErrorLogForParameterShortness("asMain(meisai_vbs.asp)", "apintReqHyojijun is wrong :" & apintReqHyojijun, apstrLogName)
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS
        Exit Function
    End If
    
    
    '部門チェック実施
    If Not afCheckBumon(apstrReqBumonMeisho,apintReqBumonCd,apintReqZenBumonFlag) Then
        Exit Function
    End If
    
    '全部門発注の場合は前週実績の自動表示を行わない
    If apintReqZenBumonFlag = 1 Then
        apintReqZenshuJissekiHyojiKubun = 0
        apintReqBumonCd = 0
    End If

    '検索後表示検索条件の有無をセット
    If apintreqHyojiKensakuKomokuHatchuBunrui = 0 _
        And apintreqHyojiKensakuKomokuShiiresaki = 0 _
        And apintreqHyojiKensakuKomokuHaisoPattern = 0 _
        And apintreqHyojiKensakuKomokuShokuzaiDaibunrui = 0 _
        And apintreqHyojiKensakuKomokuShokuzaiChubunrui = 0 _
        And apintReqHyojiKensakuKomokuShokuzaiCD = 0 _
        And apintReqHyojiKensakuKomokuShokuzaiMeisho = 0 Then
        '表示検索項目が存在しない
        apHyojiKensakuKomoku_ExistsFlag = False
    Else
        '表示検索項目が存在する
        apHyojiKensakuKomoku_ExistsFlag = True
    End If

    afSetRequestValue = True
End Function

'************************************************************************
'*  関数名      : afGetH_HatchuHohoKanri
'*  機能概要    : 通常発注方法データを取得
'*  引数        : rH_HatchuHohoKanri()：通常発注方法データ格納用配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.11.25 通常発注方法の取得を修正 by 吉村
'*              : Rev 17.1.26  No.16_055 通常発注方法取得時の条件について修正 by 藤本
'************************************************************************
Function afGetH_HatchuHohoKanri(ByRef rH_HatchuHohoKanri())
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afGetH_HatchuHohoKanri = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [M_店舗].[店舗名称]"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[規定部門CD], 0) AS 規定部門CD"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[部門別入力区分], 0) AS 部門別入力区分"
    xSql = xSql & ",ISNULL([H_発注方法管理F].[既定発注分類種別], 0) AS 既定発注分類種別"
    '規定発注分類は発注分類セレクトのvalue値の形式にする
    xSql = xSql & ",CASE WHEN [H_発注方法管理F].[規定発注分類] IS NULL"
    xSql = xSql & " THEN ''"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE [H_発注方法管理F].[規定発注分類]"
    xSql = xSql & "   WHEN 0 THEN '0'"              '選択無し
    xSql = xSql & "   WHEN 99998 THEN '0999998'"    'オーダーブック未登録食材
    xSql = xSql & "   WHEN 99999 THEN '0999999'"    'オーダーブック登録済み食材
    xSql = xSql & "   ELSE "
    xSql = xSql & "     CASE ISNULL([H_発注方法管理F].[既定発注分類種別], 0)"   '店舗発注分類 or 業態発注分類
    xSql = xSql & "     WHEN 0 THEN '0' + CONVERT(VARCHAR, ISNULL(CASE WHEN [M_発注分類制御_店舗].[OB制御区分] = 2 THEN 9 ELSE [M_発注分類制御_店舗].[OB制御区分] END, 0))"
    xSql = xSql & "     WHEN 1 THEN '19'"
    xSql = xSql & "     END + RIGHT('0000' + CONVERT(VARCHAR, [H_発注方法管理F].[規定発注分類]),5)"
    xSql = xSql & "   END"
    xSql = xSql & " END"
    xSql = xSql & " AS 規定発注分類"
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
    xSql = xSql & " AND [H_発注方法管理F].[店舗CD] = ? "
    Call xParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)   'ﾛｸﾞｲﾝ店舗CD
    xSql = xSql & " AND [H_発注方法管理F].[設定ﾕｰｻﾞID] IN ('', ?)" '[設定ﾕｰｻﾞID]=''は古いデータに存在
    Call xParameterList.AddVarchar((Session("LogonID")), 8)     'ﾕｰｻﾞID
    xSql = xSql & " LEFT JOIN [M_発注分類制御_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類制御_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = [H_発注方法管理F].[規定発注分類]"
    xSql = xSql & " AND [H_発注方法管理F].[既定発注分類種別] = 0"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [H_発注方法管理F].[設定ﾕｰｻﾞID] DESC"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)       '店舗CD
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rH_HatchuHohoKanri, "afGetH_HatchuHohoKanri(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetH_HatchuHohoKanri = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
    Set xParameterList = Nothing
    
End Function

'************************************************************************
'*  関数名      : afCheckBumon
'*  機能概要    : 部門チェック
'*  引数        : apstrReqBumonMeisho：部門名称(Out)
'*              : vBumonCD           ：部門CD(In)
'*              : vZenBumonFlag      ：全部門フラグ(In)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.1.17  発注合計金額（明細）が計算されない不具合対応 by 高木
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】SQL_NGは戻り値をFalseに修正 by 吉村
'************************************************************************
Function afCheckBumon(ByRef apstrReqBumonMeisho,ByVal vBumonCD,ByVal vZenBumonFlag)
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xResultCode
    Dim xIdx
    Dim xMaxBumonCnt

    afCheckBumon = False

    Select Case cfGetDeviceTypeWithoutOS()
        Case G_CON_DEVICE_PC
            '最大部門数設定
            xMaxBumonCnt = 10
        Case G_CON_DEVICE_TABLET
            '最大部門数設定
            xMaxBumonCnt = 5
        Case G_CON_DEVICE_SMARTPHONE
            'PC以外の全部門発注は不可
            If vZenBumonFlag = 1 Then
                '「スマートフォン端末から全部門発注は行えません。発注条件設定画面より、部門を選択してください。」
                Response.Redirect("../thf010/default.asp?hidBumonCheck=4")
                Exit Function
            End If
    End Select

    '発注状況一覧を介さずに全部門発注は不可。
    If afIsTransitionFromMenu() Then
        If vZenBumonFlag = 1 Then
            '「部門名に全部門が選択された場合は、発注状況一覧より発注入力を行う仕入先を選択してください。」
            Response.Redirect("../thf010/default.asp?hidBumonCheck=5")
            Exit Function
        End If
    End If

	Set xParameterList = New ParameterList
    
    apstrReqBumonMeisho = ""
    afCheckBumon = True
    
    '◇＠部門コード = 0 の場合
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.部門CD "
    xSql = xSql & "FROM M_部門 AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.店舗CD = ? "
    xSql = xSql & "    AND ISNULL(M.終了日付, '9999/99/99') >= CONVERT(VARCHAR, GETDATE(), 111) "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apBumonCount, xTempTable, "afCheckBumon(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apBumonCDExistFlg = 1
    Case SQL_DATA_NONE
        apintReqBumonCd = 0
        apstrReqBumonMeisho = ""
        apBumonCDExistFlg = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        afCheckBumon = False
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
    xParameterList.Clear()
    
    If apBumonCount <> 0 And apBumonCDExistFlg = 1 And vZenBumonFlag <> 1 Then
        '◇＠部門コード <> 0 の場合
        apBumonCount = 0    '全部門表示の場合の部門数(部門指定の場合、0固定)

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      M.部門名称 "
        xSql = xSql & "FROM M_部門 AS M  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M.企業CD = ? "
        xSql = xSql & "    AND M.店舗CD = ? "
        xSql = xSql & "    AND M.部門CD = ? "
        xSql = xSql & "    AND ISNULL(M.終了日付, '9999/99/99') >= CONVERT(VARCHAR, GETDATE(), 111) "

	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)   	'店舗CD
	    Call xParameterList.AddNumeric(vBumonCD, 4, 0)	            '部門CD

        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apstrReqBumonMeisho, "afCheckBumon(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afCheckBumon = True
        Case SQL_DATA_NONE
            apintReqBumonCd = 0
            apstrReqBumonMeisho = ""
            afCheckBumon = True
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            afCheckBumon = False
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        End Select

    End If
    Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afCheckM_KamokuHenkanSettei
'*  機能概要    : 科目指定ありの全部門発注で、かつ、科目変換ﾏｽﾀにﾃﾞｰﾀが存在する場合、発注入力不可とする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afCheckM_KamokuHenkanSettei()
    Dim xSql
	Dim xParameterList
    Dim xResultCode

    afCheckM_KamokuHenkanSettei = False

    apHatchuJokenSetteiButtonDisplayFlag = True
    apHatchuJokyoIchiranButtonDisplayFlag = True

    If apintReqShiteiKamokuCD = 0 Then
        '科目指定無しの場合、チェックOK
        afCheckM_KamokuHenkanSettei = True
        Exit Function
    End If

    If apintReqZenBumonFlag = 0 Then
        '全部門でない場合、チェックOK
        afCheckM_KamokuHenkanSettei = True
        Exit Function
    End If
        
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM M_科目変換設定 AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afCheckM_KamokuHenkanSettei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '科目変換ﾏｽﾀにﾃﾞｰﾀが存在する場合、発注入力不可
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_KAMOKUSHITEI_ZENBUMON_FUKA
        'apKamokuShitei_Zenbumon_KamokuHenkanFlag = True
        afCheckM_KamokuHenkanSettei = True
        '発注条件設定ボタンを表示する
        apHatchuJokenSetteiButtonDisplayFlag = True
        apHatchuJokyoIchiranButtonDisplayFlag = False
    %>
        <script type="text/javascript" src="../../../food/common/javascript/jquery.js"></script>
        <script type="text/javascript">
            $(function () {
                $("img[name=imgCmdOrderConditionSetting]").css("display", "block");
                $("img[name=imgCmdOrderConditionSetting]").click(function () {
                    location.href = '../thf010/default.asp';
                });
            });
        </script>
    <%    
    Case SQL_DATA_NONE
        '科目変換ﾏｽﾀにﾃﾞｰﾀが存在しない場合、チェックOK
        afCheckM_KamokuHenkanSettei = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
End Function

'************************************************************************
'*  関数名      : asSetHatchuSoteibiForDisplay
'*  機能概要    : 表示用の発注想定日　（yyyy年mm月dd日（曜日） 形式に）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Sub asSetHatchuSoteibiForDisplay()
    Dim xHatchuSoteibi_Year     '発注想定日(年)
    Dim xHatchuSoteibi_Month    '発注想定日(月)
    Dim xHatchuSoteibi_Day      '発注想定日(日)
    Dim xHatchuSoteibi_WeekDay  '発注想定日(曜日)

    '発注想定日を年月日に分割
    Call csConvertDateToYMD(apstrReqHatchuSoteibi,xHatchuSoteibi_Year,xHatchuSoteibi_Month,xHatchuSoteibi_Day)
    '発注想定日(曜日)
    xHatchuSoteibi_WeekDay = WeekdayName(WeekDay(apstrReqHatchuSoteibi), True)
    '発注想定日(表示用)
    apHatchuSoteibiForDisplay = xHatchuSoteibi_Year & "年" & xHatchuSoteibi_Month & "月" & xHatchuSoteibi_Day & "日(" & WeekdayName(WeekDay(apstrReqHatchuSoteibi), True) & ")"

End Sub

'************************************************************************
'*  関数名      : afGetHyojijunMeisho
'*  機能概要    : 表示順名称、表示順SQL取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetHyojijunMeisho()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xResultCode

    afGetHyojijunMeisho = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MNT.表示順名称 "
    xSql = xSql & "    , MNT.表示順SQL  "
    xSql = xSql & "FROM MNT_発注入力表示順 AS MNT  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT.表示順CD = ? "

	Call xParameterList.AddNumeric(apintReqHyojijun, 2, 0)   '表示順CD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTable, "afGetHyojijunMeisho(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apHyojijunMeisho = xTempTable(0,0)  '表示順名称
        apHyojijunSql    = xTempTable(1,0)  '表示順SQL
        afGetHyojijunMeisho = True
    Case SQL_DATA_NONE
        '発注入力表示順マスタが登録されていません。
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_MNT_HATCHUNYURYOKUHYOJIJUN_NODATA
        Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

End Function

'************************************************************************
'*  関数名      : afGetHatchuSupportFlag
'*  機能概要    : 発注支援機能を使用するかを判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.6.18  No.19_007  イートアンド新受発注対応 by 松尾
'*              : Rev 21.9.3   項目『発注支援方式_発注点発注方式_小数以下切上フラグ』取得追加 by 鈴木
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
Function afGetHatchuSupportFlag()
    Dim xSql
	Dim xParameterList
    Dim xCnt
    Dim xTmpArr()
	Dim xTmp
	Dim xResultCode
	
	afGetHatchuSupportFlag = False
	
	If apintReqZenBumonFlag = 1 Then
        '全部門の場合、発注支援機能を使用しない
        apUseHatchuSupportFlag = False
        afGetHatchuSupportFlag = True
        Exit Function
    End If
	
	Set xParameterList = New ParameterList
	
	'[M_発注ｺﾝﾄﾛｰﾙ]の取得
	xSql = ""
    xSql = xSql & "SELECT CASE WHEN [発注支援区分] = 1 AND [発注支援方式_発注点発注方式] = 1 "
    xSql = xSql & "            THEN 1 ELSE 0 "
    xSql = xSql & "       END AS 発注支援機能使用フラグ "
    xSql = xSql & "      ,[発注支援複合設定区分] "
    xSql = xSql & "      ,[発注支援計算区分] "
    xSql = xSql & "      ,[発注支援方式_発注点発注方式_小数以下切上フラグ] "
    xSql = xSql & "      ,[発注支援方式_発注点発注方式_発注要否判定区分] "
    xSql = xSql & "      ,[発注支援売上出庫未処理加味有無] "
    xSql = xSql & "  FROM [M_発注ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xTmpArr, "afGetHatchuSupportFlag(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apUseHatchuSupportFlag = (xTmpArr(0, 0) = 1)
        apintHatchuSupportCompositeKubun = CInt(xTmpArr(1, 0))
        apintHatchuSupportCalculateKubun = CInt(xTmpArr(2, 0))
        apintHatchuSupportFloorFlag      = CInt(xTmpArr(3, 0))
        apintHatchuSupportYouhiKubun     = CInt(xTmpArr(4, 0))
        apintHacchuSupportUriageShukkoMishoriKamiKubun = cfIIf(xTmpArr(5, 0), 1, 0)
        If Not apUseHatchuSupportFlag Then
            Set xParameterList = Nothing
            afGetHatchuSupportFlag = True
            Exit Function
        End If
    Case SQL_DATA_NONE
        '発注支援機能を使用しない
        Set xParameterList = Nothing
        apUseHatchuSupportFlag = False
        afGetHatchuSupportFlag = True
        Exit Function
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	xParameterList.Clear()
	
	
	'[M_店舗].[自動発注区分]の取得
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " [自動発注区分] "
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTmp, "afGetHatchuSupportFlag(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '[自動発注区分]が"しない(=0)"の場合は発注支援機能を使用しない
        If cfTryCLng(xTmp,0) = 0 Then
            apUseHatchuSupportFlag = False
        Else
            apUseHatchuSupportFlag = True
        End If
    Case SQL_DATA_NONE
        'ﾛｸﾞの出力
        Call csOutputSqlLogError_Param("afGetHatchuSupportFlag(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetHatchuSupportFlag = True

End Function

Function afExpandRecipe()
'************************************************************************
'*  関数名      : afExpandRecipe
'*  機能概要    : 必要な場合レシピ展開を実行する
'*  引数        : 無し
'*  戻り値      : True ：正常、False：異常
'*  備考        : 
'*  更新履歴    : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 23.6.9   V2A9-449 スマホで発注画面が開かない（help-6953） by 鈴木
'************************************************************************
    Dim xSql
    Dim xTenpoMenuFlag
    Dim xParameterList
    Dim xResultCode
    Dim xCreateDateTime
    Dim xTempTbl()
    Dim xTempCnt
    Dim xObjRecipe
    Dim xResult

    afExpandRecipe = False

    Set xParameterList = New ParameterList
    xCreateDateTime = cfSetDatetime()

    '店舗メニュー利用判定
    xSql = ""
    xSql = xSql & "SELECT TOP 1 *"
    xSql = xSql & "  FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & "   AND 店舗CD = ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)  '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)      '店舗CD
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afExpandRecipe(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '店舗ﾒﾆｭｰあり
        xTenpoMenuFlag = True
    Case SQL_DATA_NONE
        '店舗ﾒﾆｭｰ無し
        xTenpoMenuFlag = False
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear()

    'レシピ展開対象登録
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & "     ( [SESSIONID]"
    xSql = xSql & "     , [作成日時]"
    xSql = xSql & "     , [企業CD]"
    xSql = xSql & "     , [業態CD]"
    xSql = xSql & "     , [店舗CD]"
    xSql = xSql & "     , [メニューCD]"
    xSql = xSql & "     , [メニュー区分]"
    xSql = xSql & "     , [事前登録フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT ? [SESSIONID]"
    xSql = xSql & "     , ? [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(xCreateDateTime, 19)     '作成日時
    xSql = xSql & "     , M_店舗.企業CD"
    xSql = xSql & "     , 0 AS [業態CD]"
    xSql = xSql & "     , M_店舗.店舗CD"
    xSql = xSql & "     , TMP_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & "     , 0 AS [メニュー区分]"
    xSql = xSql & "     , 1 AS [事前登録フラグ]"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " INNER JOIN "
    If xTenpoMenuFlag = True Then
        xSql = xSql & "       M_店舗ﾒﾆｭｰ AS TMP_ﾒﾆｭｰ WITH(NOLOCK)"
        xSql = xSql & "    ON TMP_ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
        xSql = xSql & "   AND TMP_ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD "
    Else
        xSql = xSql & "       M_ﾒﾆｭｰ AS TMP_ﾒﾆｭｰ WITH(NOLOCK)"
        xSql = xSql & "    ON TMP_ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
        xSql = xSql & "   AND TMP_ﾒﾆｭｰ.業態CD = M_店舗.業態CD "
    End If
    xSql = xSql & " WHERE M_店舗.企業CD = ? "
    xSql = xSql & "   AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)   '店舗CD
    xSql = xSql & "   AND NOT EXISTS"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM TMP_レシピ展開_メニュー"
    xSql = xSql & "         WHERE TMP_レシピ展開_メニュー.企業CD = M_店舗.企業CD"
    xSql = xSql & "           AND TMP_レシピ展開_メニュー.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "           AND TMP_レシピ展開_メニュー.メニューCD = TMP_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & "       )"
    xSql = xSql & "   AND (   EXISTS"
    xSql = xSql & "             (SELECT *"
    xSql = xSql & "                FROM M_店舗ﾚｼﾋﾟ WITH(NOLOCK)"
    xSql = xSql & "               WHERE M_店舗ﾚｼﾋﾟ.企業CD = M_店舗.企業CD"
    xSql = xSql & "                 AND M_店舗ﾚｼﾋﾟ.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "                 AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = TMP_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & "                 AND ﾒﾆｭｰ区分 = 0"
    xSql = xSql & "                 AND 新旧区分 IN(0, 2)"
    xSql = xSql & "             )"
    xSql = xSql & "        OR EXISTS"
    xSql = xSql & "             (SELECT * "
    xSql = xSql & "                FROM M_ﾚｼﾋﾟ WITH(NOLOCK)"
    xSql = xSql & "               WHERE M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD"
    xSql = xSql & "                 AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD"
    xSql = xSql & "                 AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = TMP_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & "                 AND ﾒﾆｭｰ区分 = 0"
    xSql = xSql & "                 AND 新旧区分 IN(0, 2)"
    xSql = xSql & "             )"
    xSql = xSql & "       )"
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afExpandRecipe(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    If xTempCnt = 0 Then
        afExpandRecipe = True
        Exit Function
    End If
    
    'レシピ展開実行
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe(meisai_vbs.asp)", "【CreateObjectエラー】")
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    If apblnConst_DebugMode Then
        Call csOutputLogTxt(err.number, "afExpandRecipe(meisai_vbs.asp):ExpandRecipe_Menu("""&Session.SessionID&""", """&xCreateDateTime&""", "&aplngLogonKigyoCd&", """", "&apintReqTenpoCd&", """")", "Debug", apstrLogName)
    End If
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, xCreateDateTime, aplngLogonKigyoCd, "", apintReqTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe(meisai_vbs.asp)", "【レシピ展開エラー】")
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0

    afExpandRecipe = True

End Function

'************************************************************************
'*  関数名      : afGetHatchuAmountPatternDataList
'*  機能概要    : 発注点数量パターンリストの取得処理
'*  引数        : ByRef rListTbl        ：リストデータ(OUT)
'*              : ByRef rListCnt        ：検索結果レコード数(OUT)
'*              : ByRef rintSetteiKubun ：発注点数量パターン設定区分(OUT)(0:設定無し 1:業態設定 2:店舗設定)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : データが存在しない場合は発注支援機能を使用しない
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.6.18  No.19_007  イートアンド新受発注対応 by 松尾
'************************************************************************
Function afGetHatchuAmountPatternDataList(ByRef rListTbl(), ByRef rListCnt, ByRef rintSetteiKubun)
    Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    afGetHatchuAmountPatternDataList = False
    
    Set xParameterList = New ParameterList

    If apintHatchuSupportCompositeKubun = 1 Then
        '◆店舗・業態設定の取得
	    'SQL文
	    xSql = ""
	    xSql = xSql & "SELECT [発注点数量ﾊﾟﾀｰﾝCD] "
	    xSql = xSql & "      ,[発注点数量ﾊﾟﾀｰﾝ名称] "
	    xSql = xSql & "  FROM [M_発注点数量ﾊﾟﾀｰﾝ] WITH(NOLOCK) "
	    xSql = xSql & " WHERE 企業CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    xSql = xSql & "   AND EXISTS ( "
	    xSql = xSql & "               SELECT * "
	    xSql = xSql & "                 FROM [M_食材管理設定] WITH(NOLOCK) "
	    xSql = xSql & "                WHERE [企業CD] = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
        xSql = xSql & "                  AND ((    [業態CD] = 0 "
	    xSql = xSql & "                        AND [店舗CD] = ? "
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
        xSql = xSql & "                       ) OR (    [店舗CD] = 0"
        xSql = xSql & "                             AND [業態CD] = ( "
	    xSql = xSql & "                                        SELECT [業態CD] "
	    xSql = xSql & "                                          FROM [M_店舗] WITH(NOLOCK) "
	    xSql = xSql & "                                         WHERE [企業CD] = ? "
	    xSql = xSql & "                                           AND [店舗CD] = ?) "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
        xSql = xSql & "                      )) "
	    xSql = xSql & "   AND [発注点数量ﾊﾟﾀｰﾝCD] = [M_発注点数量ﾊﾟﾀｰﾝ].[発注点数量ﾊﾟﾀｰﾝCD]) "
	    xSql = xSql & " ORDER BY [発注点数量ﾊﾟﾀｰﾝCD] "
	
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetHatchuAmountPatternDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            '発注支援機能を使用する
		    rintSetteiKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_TENPO
		    afGetHatchuAmountPatternDataList = True
        Case SQL_DATA_NONE
		    Erase rListTbl
		    rListCnt = 0
		    '発注支援機能を使用しない
            apUseHatchuSupportFlag = False
            rintSetteiKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_NONE
		    afGetHatchuAmountPatternDataList = True
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select
    Else
        '◆店舗設定の取得
	    'SQL文
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " [発注点数量ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & " FROM [M_発注点数量ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	    xSql = xSql & " WHERE 企業CD = ?"
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    xSql = xSql & "  AND EXISTS ("
	    xSql = xSql & "     SELECT *"
	    xSql = xSql & "     FROM [M_食材管理設定] WITH(NOLOCK)"
	    xSql = xSql & "     WHERE [企業CD] = ?"
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    xSql = xSql & "     AND [業態CD] = 0"
	    xSql = xSql & "     AND [店舗CD] = ?"
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
	    xSql = xSql & "     AND [発注点数量ﾊﾟﾀｰﾝCD] = [M_発注点数量ﾊﾟﾀｰﾝ].[発注点数量ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & " )"
	    xSql = xSql & " ORDER BY"
	    xSql = xSql & " [発注点数量ﾊﾟﾀｰﾝCD]"
	
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetHatchuAmountPatternDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		    Set xParameterList = Nothing
		    '店舗設定を使用
		    rintSetteiKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_TENPO
		    afGetHatchuAmountPatternDataList = True
		    Exit Function
        Case SQL_DATA_NONE
		    Erase rListTbl
		    xParameterList.Clear()
		    '業態設定の取得へ
        Case Else
            'SQL_NG
	        Set xParameterList = Nothing
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
	        Exit Function
        End Select
	
	    '◆業態設定の取得
	    'SQL文
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " [発注点数量ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & " FROM [M_発注点数量ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	    xSql = xSql & " WHERE 企業CD = ?"
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0) 
	    xSql = xSql & " AND EXISTS ("
	    xSql = xSql & "     SELECT *"
	    xSql = xSql & "     FROM [M_食材管理設定] WITH(NOLOCK)"
	    xSql = xSql & "     WHERE [企業CD] = ?"
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    xSql = xSql & "     AND [業態CD] = ("
	    xSql = xSql & "                     SELECT [業態CD]"
	    xSql = xSql & "                     FROM [M_店舗] WITH(NOLOCK)"
	    xSql = xSql & "                     WHERE [企業CD] = ?"
	    xSql = xSql & "                     AND [店舗CD] = ?"
	    xSql = xSql & "                    )"
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
	    xSql = xSql & "     AND [店舗CD] = 0"
	    xSql = xSql & "     AND [発注点数量ﾊﾟﾀｰﾝCD] = [M_発注点数量ﾊﾟﾀｰﾝ].[発注点数量ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & " )"
	    xSql = xSql & " ORDER BY"
	    xSql = xSql & " [発注点数量ﾊﾟﾀｰﾝCD]"
	
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetHatchuAmountPatternDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		    '業態設定を使用
		    rintSetteiKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_GYOTAI
		    afGetHatchuAmountPatternDataList = True
        Case SQL_DATA_NONE
		    Erase rListTbl
		    rListCnt = 0
		    '発注支援機能を使用しない
            apUseHatchuSupportFlag = False
            rintSetteiKubun = P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_NONE
		    afGetHatchuAmountPatternDataList = True
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select
    End If
    
	Set xParameterList = Nothing
    
    
End Function

'************************************************************************
'*  関数名      : afGetHatchuTanaoroshiDifference
'*  機能概要    : 最終棚卸日と[M_発注棚卸差異日数].[差異日数]の取得
'*  引数        : ByRef rstrTanaoroshiDate：最終棚卸日(OUT)
'*              : ByRef rintDayCnt_Master ：マスタ設定値(OUT)
'*              : ByRef rintDayCnt_Fact   ：実際の差異日数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 棚卸日と発注日の差異が設定値を超えた場合、検索実行前の入力チェックでアラートを出す
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetHatchuTanaoroshiDifference(ByRef rstrTanaoroshiDate, ByRef rintDayCnt_Master, ByRef rintDayCnt_Fact)
    Dim xSql
	Dim xParameterList
	Dim xstrHatchuDate
	Dim xstrTanaoroshiDate
	Dim xTemp
    Dim xResultCode
	
	afGetHatchuTanaoroshiDifference = False

    Set xParameterList = New ParameterList
	
	'【1.棚卸日を取得】
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    MAX([年月日]) AS 最終棚卸日 "
    xSql = xSql & "FROM [G_棚卸F] WITH (NOLOCK) "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND [店舗CD] = ? "
    xSql = xSql & "AND [部門CD] = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
	Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	        '店舗CD    
    Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)	        '部門CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHatchuTanaoroshiDifference(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xstrTanaoroshiDate = cfTryCstr(xTemp)  '棚卸日
    Case SQL_DATA_NONE
        xstrTanaoroshiDate = ""
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	If xstrTanaoroshiDate = "" Then
	    '棚卸のデータが無い場合はアラートを出さない
	    rstrTanaoroshiDate= ""
	    rintDayCnt_Master = 0
	    rintDayCnt_Fact   = 0
	    Set xParameterList = Nothing
	    afGetHatchuTanaoroshiDifference = True
	    Exit Function
	Else
	    xstrTanaoroshiDate = cfFormatDateYMD(xstrTanaoroshiDate)
	    rstrTanaoroshiDate = xstrTanaoroshiDate
	End If
	
	xParameterList.Clear()
	
	
	'【2.マスタの設定値を取得】
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " [差異日数] "
    xSql = xSql & " FROM [M_発注棚卸差異日数] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_発注棚卸差異日数].[企業CD] = ?"
    xSql = xSql & " AND [M_発注棚卸差異日数].[店舗CD] = ?"
    
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHatchuTanaoroshiDifference(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintDayCnt_Master = cfTryCLng(xTemp, 0)
    Case SQL_DATA_NONE
        rintDayCnt_Master = 0
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	'【3.実際の差異日数を求める】
	xstrHatchuDate = cfFormatDateYMD(apstrReqHatchuSoteibi)
	xTemp = DateDiff("d", xstrTanaoroshiDate, xstrHatchuDate)
	rintDayCnt_Fact = cfTryCLng(xTemp, 0)
	
	afGetHatchuTanaoroshiDifference = True

End Function

'************************************************************************
'*  関数名      : afGetUriageShukkoDate
'*  機能概要    : 最終売上出庫日
'*  引数        : ByRef rstrUriageShukkoDate：最終売上出庫日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.6.18  No.19_007  イートアンド新受発注対応 新規作成 by 松尾
'************************************************************************
Function afGetUriageShukkoDate(ByRef rstrUriageShukkoDate)
    Dim xSql
	Dim xParameterList
	Dim xTemp
    Dim xResultCode
	
	afGetUriageShukkoDate = False

    Set xParameterList = New ParameterList
	
	'【最終売上出庫日の取得】
	xSql = ""
    xSql = xSql & "SELECT MAX([出庫日]) AS 最終売上出庫日 "
    xSql = xSql & "  FROM [G_出庫F] WITH (NOLOCK) "
    xSql = xSql & " WHERE [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [出庫区分] = 0 "  '0：売上出庫
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
	Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	        '店舗CD    
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetUriageShukkoDate(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rstrUriageShukkoDate = cfTryCstr(xTemp)  '最終売上出庫日
    Case SQL_DATA_NONE
        xstrUriageShukkoDate = ""
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
	
	afGetUriageShukkoDate = True

End Function

'************************************************************************
'*  関数名      : afGetM_MishiyoPGMenu
'*  機能概要    : アスピットメニュー選択のデータより、発注状況一覧・発注条件設定ボタンの表示可非を判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_MishiyoPGMenu()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xResultCode

    afGetM_MishiyoPGMenu = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM M_未使用PGﾒﾆｭｰ AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.ﾕｰｻﾞID = ? "
    xSql = xSql & "    AND M.LINKURL = '../th_order/thf010/default.asp' "
    xSql = xSql & " "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddVarchar(Session("LogonID"), 8)	    'ﾕｰｻﾞID

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetM_MishiyoPGMenu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apHatchuJokenSetteiButtonDisplayFlag = apHatchuJokenSetteiButtonDisplayFlag And False
    Case SQL_DATA_NONE
        apHatchuJokenSetteiButtonDisplayFlag = apHatchuJokenSetteiButtonDisplayFlag And True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select


	xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM M_未使用PGﾒﾆｭｰ AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.ﾕｰｻﾞID = ? "
    xSql = xSql & "    AND M.LINKURL = '../th_order/thf100/default.asp' "
    xSql = xSql & " "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddVarchar(Session("LogonID"), 8)	    'ﾕｰｻﾞID

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetM_MishiyoPGMenu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '発注状況一覧ボタン表示不可
        apHatchuJokyoIchiranButtonDisplayFlag = apHatchuJokyoIchiranButtonDisplayFlag And False   
    Case SQL_DATA_NONE
        '発注状況一覧ボタン表示可
        apHatchuJokyoIchiranButtonDisplayFlag = apHatchuJokyoIchiranButtonDisplayFlag And True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

    afGetM_MishiyoPGMenu = True
End Function

'************************************************************************
'*  関数名      : afGetCurrentTime
'*  機能概要    : 現在時刻を取得
'*  引数        : ByRef rCurrentTime：現在時刻(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetCurrentTime(ByRef rCurrentTime)
    Dim xSql
    Dim xResultCode

    afGetCurrentTime = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CONVERT(VARCHAR,GETDATE(),111) + ' ' + CONVERT(VARCHAR, GETDATE(), 108) AS 現在時刻 "

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, rCurrentTime, "afGetCurrentTime(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetCurrentTime = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

End Function

Function afGetHyojiKensakuKomoku()
'************************************************************************
'*  関数名      : afGetHyojiKensakuKomoku
'*  機能概要    : 表示検索項目を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 店舗ログイン時のみ通る(本部ログイン時は必ず発注条件設定の設定値を使う為)
'*              : 使用していない関数です。(2015/10/09現在)
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xResultCode

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 *  "
    xSql = xSql & "FROM (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              1 AS ORDER用 "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_発注分類 "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_仕入先 "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_配送ﾊﾟﾀｰﾝ "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_食材大分類 "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_食材中分類 "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_食材ｺｰﾄﾞ "
    xSql = xSql & "            , H_発注方法管理F.表示検索項目_食材名称  "
    xSql = xSql & "        FROM H_発注方法管理F WITH (NOLOCK)  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            H_発注方法管理F.企業CD = ?  "
    xSql = xSql & "            AND H_発注方法管理F.店舗CD = ?  "
    xSql = xSql & "            AND H_発注方法管理F.ﾕｰｻﾞID = ?  "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)			'店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar((Session("LogonID")), 8)	            'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & "            AND EXISTS (  "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                      *  "
    xSql = xSql & "                FROM M_発注ｺﾝﾄﾛｰﾙ WITH (NOLOCK)  "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)			'企業CD:Numeric(8, 0)
    xSql = xSql & "                    AND M_発注ｺﾝﾄﾛｰﾙ.店舗設定許可 = 1 "
    xSql = xSql & "            )  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              2 AS ORDER用 "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_発注分類 "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_仕入先 "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_配送ﾊﾟﾀｰﾝ "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_食材大分類 "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_食材中分類 "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_食材ｺｰﾄﾞ "
    xSql = xSql & "            , M_発注ｺﾝﾄﾛｰﾙ.表示検索項目_食材名称  "
    xSql = xSql & "        FROM M_発注ｺﾝﾄﾛｰﾙ WITH (NOLOCK)  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)			'企業CD:Numeric(8, 0)
    xSql = xSql & "    ) AS TMP_表示検索項目  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    TMP_表示検索項目.ORDER用 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, apHyojiKensakuKomoku, "afGetHyojiKensakuKomoku(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintreqHyojiKensakuKomokuHatchuBunrui      = apHyojiKensakuKomoku(1,0)   '表示検索項目_発注分類
        apintreqHyojiKensakuKomokuShiiresaki        = apHyojiKensakuKomoku(2,0)   '表示検索項目_仕入先
        apintreqHyojiKensakuKomokuHaisoPattern      = apHyojiKensakuKomoku(3,0)   '表示検索項目_配送パターン
        apintreqHyojiKensakuKomokuShokuzaiDaibunrui = apHyojiKensakuKomoku(4,0)   '表示検索項目_食材大分類
        apintreqHyojiKensakuKomokuShokuzaiChubunrui = apHyojiKensakuKomoku(5,0)   '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = apHyojiKensakuKomoku(6,0)   '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = apHyojiKensakuKomoku(7,0)   '表示検索項目_食材名称

        If CLng(apintreqHyojiKensakuKomokuHatchuBunrui) = 0 _
            And CLng(apintreqHyojiKensakuKomokuShiiresaki) = 0 _
            And CLng(apintreqHyojiKensakuKomokuHaisoPattern) = 0 _
            And CLng(apintreqHyojiKensakuKomokuShokuzaiDaibunrui) = 0 _
            And CLng(apintreqHyojiKensakuKomokuShokuzaiChubunrui) = 0 _
            And CLng(apintReqHyojiKensakuKomokuShokuzaiCD) = 0 _
            And CLng(apintReqHyojiKensakuKomokuShokuzaiMeisho) = 0 Then
            '表示検索項目が存在しない
            apHyojiKensakuKomoku_ExistsFlag = False
        Else
            '表示検索項目が存在する
            apHyojiKensakuKomoku_ExistsFlag = True
        End If

		afGetHyojiKensakuKomoku = True
    Case SQL_DATA_NONE
        Default_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select


	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afGetM_HatchuHyojiKensu
'*  機能概要    : 抽出最大件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_HatchuHyojiKensu()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xResultCode

    afGetM_HatchuHyojiKensu = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "    TEMP.発注入力表示件数  "
    xSql = xSql & "FROM (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M.企業CD "
    xSql = xSql & "            , M.発注入力表示件数  "
    xSql = xSql & "        FROM M_発注表示件数 AS M  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M.企業CD IN (0, ? )  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              - 1 "
    xSql = xSql & "            , " & P_CON_MAX_DISPLAY_COUNT & " AS 発注入力表示件数 "
    xSql = xSql & "    ) AS TEMP  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    TEMP.企業CD DESC "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apMaxDisplayCount, "afGetM_HatchuHyojiKensu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetM_HatchuHyojiKensu = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afGet_FcKubun
'*  機能概要    : FC区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGet_FcKubun()
    Dim xSql
	Dim xParameterList
	Dim xTemp
    Dim xResultCode

    afGet_FcKubun = False
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 真FC区分 "
    xSql = xSql & " FROM M_店舗 WITH (NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & " AND 店舗CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)	'店舗CD:Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGet_FcKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apintTenpoFcKubun = cfTryCLng(xTemp, 0)
    	afGet_FcKubun = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

End Function
        
Function afGetTenpoIdx(ByRef vTenpoIdx)
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 表示順を取得
'*	引数		: なし
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　　: Rev 16.9.9 No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList
Dim xResultCode
Dim xTenpCd
	
	afGetTenpoIdx = False

    Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ? "
	xSql = xSql & " AND 表示店舗CD = ? "
        
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '出力指定, numeric(8, 0)
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)         '出力指定, numeric(4, 0)
	'SQL実行
        
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTenpCd, "afGetTenpoIdx(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    vTenpoIdx = CLng(xTenpCd)
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetTenpoIdx = True
	
End Function

Function afTryCLng(ByVal vValue, ByVal vDefault)
'************************************************************************
'*  関数名      : Function afTryCLng
'*  機能概要    : vValueがIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : ByVal vValue   : 元の値
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : CLng(vValue)、またはvDefault
'*  備考        : チェック用
'*  更新履歴　　: Rev 16.9.9 No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
    Dim xMessage
On Error Resume Next
    afTryCLng = CLng(vValue)

    'エラーが発生した事を確認する
    If Err.Number <> 0 Then
        'エラーの内容を表示
        afTryCLng = vDefault
        xMessage = ""
        xMessage = xMessage &err.Description
        xMessage = xMessage &" afTryCLngで変換エラー発生 変換しようとした値『" & vValue & "』 ﾛｸﾞｵﾝ企業CD『"& aplngLogonKigyoCd &"』ﾛｸﾞｵﾝﾕｰｻﾞID『"& apstrLogonUserId &"』店舗区分『"& apstrComType &"』"
        xMessage = xMessage & "店舗CD『"& CLng(Request("hidTenpoCD")) &"』"
        xMessage = xMessage & "部門名称『"& Request("hidBumonMeisho") &"』"
        xMessage = xMessage & "全部門フラグ『"& CLng(Request("hidZenBumonFlag")) &"』"
        xMessage = xMessage & "発注分類コード『"& Request("hidHatchuBunruiCD") &"』"
        xMessage = xMessage & "前週実績表示区分『"& CLng(Request("hidZenshuJissekiHyojiKubun")) &"』"
        xMessage = xMessage & "自動表示区分『"& CLng(Request("hidJidoHyojiKubun")) &"』"
        xMessage = xMessage & "配送区分『"& CLng(Request("hidHaisoKubun")) &"』"
        xMessage = xMessage & "仕入先CD『"& CLng(Request("hidShiiresakiCD")) &"』"
        xMessage = xMessage & "配送パターンCD『"& CLng(Request("hidHaisoPatternCD")) &"』"
        xMessage = xMessage & "即受追加発注区分『"& CLng(Request("hidTuikaHaisoKubun")) &"』"
        xMessage = xMessage & "WH_発注状況一覧2014の作成日時『"& Request("hidWorkCreateDateTime_THF100") &"』"
        xMessage = xMessage & "発注状況一覧からの遷移用『"& Request("hidBackInfo") &"』"
        Call csOutputLogTxt(err.number, vPlaceName & "afTryCLng(meisai_vbs.asp):" & xMessage, "Error", apstrLogName)
        'Err オブジェクトのすべてのプロパティの設定値をクリアします
        Err.Clear()
    End If

End Function
%>
