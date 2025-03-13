<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 14. 9.9  商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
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
	'部門基点日を取得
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
	'検索部に表示するデータを取得
	'--------------------------------------------------
    '表示用の発注想定日　（yyyy年mm月dd日（曜日） 形式に）
    Call asSetHatchuSoteibiForDisplay()
	
    '表示用の表示順を取得
	If Not afGetHyojijunMeisho() Then
		Exit Sub
	End If

    '基点日を算出
    Call asCalcKitembi()

	'--------------------------------------------------
	'アスピットメニュー選択のデータより、発注状況一覧・発注条件設定ボタンの表示可非を判断
	'--------------------------------------------------
	If Not afGetM_MishiyoPGMenu() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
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

	'仕入先リストの存在チェック
	If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL,"",apintReqTenpoCd,apstrReqHatchuSoteibi,apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA
		Exit Sub
	End If
	
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA
		Exit Sub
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
    
	apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL
	
End Sub

Function afGetM_HatchuControl()
'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
        Else
            apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加 by 吉村
'************************************************************************
Function afSetRequestValue()
    '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 かつ メニューから直接起動時、発注方法管理データを取得
    '※引継．店舗ｺｰﾄﾞが入っているか否かで判断。
    '◆ﾊﾟﾀｰﾝ2：発注条件設定画面から遷移時、引継値を変数にセット
    Dim xH_HatchuHohoKanri()

    afSetRequestValue = False

    If afIsTransitionFromMenu() Then
        '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 かつ メニューから直接起動時
        '通常発注方法データを取得
        If Not afGetH_HatchuHohoKanri(xH_HatchuHohoKanri) Then
            Exit Function
        End If

        apintReqTenpoCd                             = CLng(Session("Wk_BrcCd"))         '店舗コード
        apstrReqTenpoMeisho                         = xH_HatchuHohoKanri(0,0)           '店舗名称
        apintReqBumonCd                             = CLng(xH_HatchuHohoKanri( 1,0))    '部門コード
        apintReqZenBumonFlag                        = CLng(xH_HatchuHohoKanri( 2,0))    '全部門フラグ
        apintReqHatchuBunruiShubetsu                = CLng(xH_HatchuHohoKanri( 3,0))    '発注分類種別
        apintReqHatchuBunruiCD                      = Cstr(xH_HatchuHohoKanri( 4,0))    '発注分類コード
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
        apintReqKirikaeYobi                         = CLng(xH_HatchuHohoKanri(15,0))    '切替曜日
        apintReqKitenYobi                           = CLng(xH_HatchuHohoKanri(16,0))    '基点曜日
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
        apintReqKirikaeYobi                         = CLng(Request("hidKirikaeYobi"))                       '切替曜日
        apintReqKitenYobi                           = CLng(Request("hidKitenYobi"))                         '基点曜日
        apintReqHyojiKensakuKomokuHatchuBunrui      = CLng(Request("hidKensakuHyojiKubun_HatchuBunrui"))    '表示検索項目_発注分類
        apintReqHyojiKensakuKomokuShiiresaki        = CLng(Request("hidKensakuHyojiKubun_Shiiresaki"))      '表示検索項目_仕入先
        apintReqHyojiKensakuKomokuHaisoPattern      = CLng(Request("hidKensakuHyojiKubun_HaisoPattern"))    '表示検索項目_配送パターン
        apintReqHyojiKensakuKomokuShokuzaiDaibunrui = CLng(Request("hidKensakuHyojiKubun_Daibunrui"))       '表示検索項目_食材大分類
        apintReqHyojiKensakuKomokuShokuzaiChubunrui = CLng(Request("hidKensakuHyojiKubun_Chubunrui"))       '表示検索項目_食材中分類
        apintReqHyojiKensakuKomokuShokuzaiCD        = CLng(Request("hidKensakuHyojiKubun_ShokuzaiCD"))      '表示検索項目_食材コード
        apintReqHyojiKensakuKomokuShokuzaiMeisho    = CLng(Request("hidKensakuHyojiKubun_ShokuzaiMeisho"))  '表示検索項目_食材名称
    End If
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    '・店舗コードが不正値の場合はパラメータ不足エラーとする。
    If IsEmpty(apintReqTenpoCd) Or Not IsNumeric(apintReqTenpoCd) Then
        Call asErrorLogForParameterShortness("afSetRequestValue(meisai_vbs.asp)", "apintReqTenpoCd is wrong :" & apintReqTenpoCd, apstrLogName)
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS
        Exit Function
    End If
    '・表示順CDが不正値の場合はパラメータ不足エラーとする。
    If IsEmpty(apintReqHyojijun) Or Not IsNumeric(apintReqHyojijun) Then
        Call asErrorLogForParameterShortness("afSetRequestValue(meisai_vbs.asp)", "apintReqHyojijun is wrong :" & apintReqHyojijun, apstrLogName)
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS
        Exit Function
    End If
    
    
    '部門チェック実施
    If Not afCheckBumon(apstrReqBumonMeisho,apintReqBumonCd,apintReqZenBumonFlag) Then
        Exit Function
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正（通常発注方法の取得を修正） by 吉村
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
    '規定前週実績表示区分～規定基点曜日は、発注基本設定で『発注条件設定画面での以下項目の設定変更を許可する』になっているかどうかを参照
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
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[週間発注での切替曜日]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[切替曜日], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 規定切替曜日"
    xSql = xSql & ",CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[店舗設定許可] = 0"
    xSql = xSql & " THEN [M_発注ｺﾝﾄﾛｰﾙ].[週間発注での基点曜日]"
    xSql = xSql & " ELSE ISNULL([H_発注方法管理F].[基点曜日], 1)"
    xSql = xSql & " END"
    xSql = xSql & " AS 規定基点曜日"
    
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】SQL_NGは戻り値をFalseに修正 by 吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Function afCheckBumon(ByRef apstrReqBumonMeisho,ByVal vBumonCD,ByVal vZenBumonFlag)
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xIdx
    Dim xResultCode

    afCheckBumon = False

    '週間発注入力での全部門発注は不可
    If vZenBumonFlag = 1 Then
        '「部門名に全部門が選択された場合は、発注状況一覧より発注入力を行う仕入先を選択してください。」
        Response.Redirect("../thf010/default.asp?hidBumonCheck=3")
        Exit Function
    End If

	Set xParameterList = New ParameterList
    
        
    apstrReqBumonMeisho = ""
    afCheckBumon = True

    '◇＠部門コード = 0 の場合
    '※部門選択なしの場合、部門ﾏｽﾀに有効な部門が存在していないかチェック
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.部門CD "
    xSql = xSql & "FROM M_部門 AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.店舗CD = ? "
    xSql = xSql & "    AND ISNULL(M.終了日付, '9999/99/99') >= ?"

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)	    '店舗CD
	Call xParameterList.AddVarchar(apstrKitenDay, 10)           '部門基点日(月度開始日)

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

    If vBumonCD <> 0 And apBumonCDExistFlg = 1 Then
        '◇＠部門コード <> 0 の場合
        '※部門選択ありの場合、部門ﾏｽﾀに有効な部門として存在しているかチェック
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      M.部門名称 "
        xSql = xSql & "FROM M_部門 AS M  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M.企業CD = ? "
        xSql = xSql & "    AND M.店舗CD = ? "
        xSql = xSql & "    AND M.部門CD = ? "
        xSql = xSql & "    AND ISNULL(M.終了日付, '9999/99/99') >= ?"

	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)   	'店舗CD
	    Call xParameterList.AddNumeric(vBumonCD, 4, 0)	            '部門CD
	    Call xParameterList.AddVarchar(apstrKitenDay, 10)           '部門基点日(月度開始日)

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
'*  関数名      : asSetHatchuSoteibiForDisplay
'*  機能概要    : 表示用の発注想定日　（yyyy年mm月dd日（曜日） 形式に）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
'*  関数名      : asCalcKitembi
'*  機能概要    : 基点日を算出
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asCalcKitembi()
    Dim xTempDiff   '差
    Dim xTempDiff1  '差1
    Dim xTempDiff2  '差2

    '基点曜日にしたがって、基点日を算出

    Select Case CLng(apintReqKitenYobi)
    Case 10
        '基点曜日 = 「当日」 の場合
        '＠基点日 = 発注想定日
        apstrKitenbi = apstrReqHatchuSoteibi
    Case 11
        '基点曜日 = 「前日」 の場合
        '＠基点日 = 発注想定日 - 1日
        apstrKitenbi = Format(DateAdd("d",-1,apstrReqHatchuSoteibi),"yyyy/mm/dd")
    Case 12
        '基点曜日 = 「前々日」 の場合
        '＠基点日 = 発注想定日 - 2日
        apstrKitenbi = Format(DateAdd("d",-2,apstrReqHatchuSoteibi),"yyyy/mm/dd")
    Case 13
        '基点曜日 = 「翌日」 の場合
        '＠基点日 = 発注想定日 ＋ 1日
        apstrKitenbi = Format(DateAdd("d", 1,apstrReqHatchuSoteibi),"yyyy/mm/dd")
    Case 1,2,3,4,5,6,7
        '基点曜日 = 「日～土」 の場合
        '「＠切替曜日」をもとに、発注想定日の曜日と切替曜日の差を算出
        '＠差１ = Weekday（発注想定日） － （切替曜日）
        '＠差１ < 0 の場合、 ＠差１ = ＠差１ + 7 をセット
        xTempDiff1 = WeekDay(apstrReqHatchuSoteibi) - CLng(apintReqKirikaeYobi)
        If xTempDiff1 < 0 Then
            xTempDiff1 = xTempDiff1 + 7
        End If

        '「＠基点曜日」をもとに、基点曜日と切替曜日の差を算出
        '＠差２ = （基点曜日） － （切替曜日）
        '＠差２ < 0 の場合、 ＠差２ = ＠差２ + 7 をセット
        xTempDiff2 = CLng(apintReqKitenYobi) - CLng(apintReqKirikaeYobi)
        If xTempDiff2 < 0 Then
            xTempDiff2 = xTempDiff2 + 7
        End If

        '＠差 = ＠差２　－　＠差１ をセット
        '＠基点日 = 発注想定日 ＋ ＠差
        xTempDiff = xTempDiff2 - xTempDiff1
        apstrKitenbi = Format(DateAdd("d", xTempDiff,apstrReqHatchuSoteibi),"yyyy/mm/dd")
    End Select
End Sub

'************************************************************************
'*  関数名      : afGetM_MishiyoPGMenu
'*  機能概要    : アスピットメニュー選択のデータより、発注状況一覧・発注条件設定ボタンの表示可非を判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
    Set xParameterList = Nothing
    Select Case xResultCode
    Case SQL_SUCCESS
        '発注条件設定ボタン表示不可
        apHatchuJokenSetteiButtonDisplayFlag = False
    Case SQL_DATA_NONE
        '発注条件設定ボタン表示可
        apHatchuJokenSetteiButtonDisplayFlag = True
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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

'************************************************************************
'*  関数名      : afGetM_HatchuHyojiKensu
'*  機能概要    : 抽出最大件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
    xSql = xSql & "    TEMP.週間発注入力表示件数  "
    xSql = xSql & "FROM "
    xSql = xSql & "    (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M.企業CD "
    xSql = xSql & "            , M.週間発注入力表示件数  "
    xSql = xSql & "        FROM M_発注表示件数 AS M  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M.企業CD IN (0, ? )  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              - 1 "
    xSql = xSql & "            , " & P_CON_MAX_DISPLAY_COUNT & " AS 週間発注入力表示件数 "
    xSql = xSql & "    ) AS TEMP  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    TEMP.企業CD DESC "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apMaxDisplayCount, "afGetM_HatchuHyojiKensu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetM_HatchuHyojiKensu = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

End Function

'************************************************************************
'*  関数名      : afGet_FcKubun
'*  機能概要    : FC区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGet_FcKubun()
    Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xTemp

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
    Set xParameterList = Nothing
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
        Exit Function
    End Select

End Function
%>
