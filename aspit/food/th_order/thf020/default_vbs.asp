<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用

	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日

    Dim apstrCurrentTime    '現在時刻

    Dim apBumonCDExistFlg                           '部門CD設定ﾌﾗｸﾞ 0:存在しない 1:存在する

    '【引継値】
    Dim apintReqTenpoCd                             '店舗CD
    Dim apTenpoIdx                                  '部門セレクタ連携用、店舗表示順
    Dim apstrReqTenpoMeisho                         '店舗名称
    Dim apintReqBumonCd                             '部門CD
    Dim apintReqBumonCdChangedFlg                   '部門CD変更フラグ
    Dim apintReqZenBumonFlag                        '全部門フラグ(0:通常、1:全部門)
    Dim apstrReqBumonMeisho                         '部門名称
    Dim apintReqHatchuBunruiShubetsu                '発注分類種別(0:店舗、1:業態)
    Dim apintReqHatchuBunruiCD                      '発注分類CD
    Dim apstrHacchuBunruiCdInitValue_Second         '発注分類CD・第二初期選択値
    Dim apintReqZenshuJissekiHyojiKubun             '前週実績表示区分(0:実績未使用 1:実績使用)
    Dim apintReqJidoHyojiKubun                      '自動表示区分(0:非表示、1:表示)
    Dim apintReqHyojijun                            '表示順
    Dim apstrReqHatchuSoteibi                       '発注想定日
    Dim apintReqShiteiKamokuCD                      '指定科目CD
    Dim apstrReqShiteiKamokuMeisho                  '指定科目名称

    Dim apintReqHyojiKensakuKomokuHatchuBunrui      '表示検索項目_発注分類(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuShiiresaki        '表示検索項目_仕入先(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuHaisoPattern      '表示検索項目_配送パターン(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuShokuzaiDaibunrui '表示検索項目_食材大分類(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuShokuzaiChubunrui '表示検索項目_食材中分類(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuShokuzaiCD        '表示検索項目_食材コード(0:検索後非表示 1:検索後表示)
    Dim apintReqHyojiKensakuKomokuShokuzaiMeisho    '表示検索項目_食材名称(0:検索後非表示 1:検索後表示)
    
    Dim apstrReqNohimbi                             '納品日
    Dim apintReqHaisoKubun                          '配送区分(1:仕入先 2:配送部門)
    Dim aplngReqShiiresakiCD                        '仕入先CD
    Dim aplngReqShiiresakiMeisho                    '仕入先名称
    Dim apintReqHaisoPatternCD                      '配送パターンCD
    Dim apintReqHaisoPatternMeisho                  '配送パターン名称
    Dim apintReqTuikaHatchuKubun                    '即受追加発注区分(0:通常 1:即受追加)
    Dim apstrReqWorkCreateDateTime_THF100           '発注状況一覧から遷移時の発注状況一覧のワーク作成日時

    Dim apstrReqBackInfo                            '発注状況一覧からの遷移用
    Dim apstrReqSenniMoto_Start                     '遷移元のさらに遷移元(遷移スタート画面)

    '【共通変数】
    Dim apHatchuSoteibiForDisplay                   '発注想定日(表示用)
    Dim apHyojijunMeisho                            '表示順名称
    Dim apHyojijunSql                               '表示順Sql
    Dim apHatchuJokenSetteiButtonDisplayFlag        '発注条件設定ボタン表示フラグ(True：表示、False：非表示)
    Dim apHatchuJokyoIchiranButtonDisplayFlag       '発注状況一覧ボタン表示フラグ(True：表示、False：非表示)
    Dim apShokuzaiChubunruiDisplayFlag              '食材中分類表示フラグ(True：表示、False：非表示)
    Dim aplngHacchuBunruiCtrl_Bumon                 '[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]
    Dim aplngHacchuBunruiCtrl_Shiiresaki            '[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_仕入先]
    Dim apMaxDisplayCount                           '抽出最大件数
    Dim apBumonCount                                '全部門表示の場合の部門数(部門指定の場合、0固定)
    Dim apUseHatchuSupportFlag                      '発注支援機能使用フラグ
    
    '発注支援機能用
    Dim apintHatchuAmountPatternKubun               '発注点数量パターン設定区分(0:設定無し 1:業態設定を使用 2:店舗設定を使用 )
    Dim aparrHatchuAmountPatternTbl()               '発注点数量パターン配列
    Dim apintHatchuAmountPatternCnt                 '発注点数量パターン配列件数

    '表示検索項目
    Dim apHyojiKensakuKomoku()                      '表示検索項目抽出結果
    Dim apHyojiKensakuKomoku_ExistsFlag             '表示検索項目存在フラグ(True：存在する、False：存在しない)

    'ｿﾌﾒﾘ使用区分
    Dim apblnSoftMeritUseFlg                        'ｿﾌﾒﾘ使用ﾌﾗｸﾞ
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
    'セッションチェック
    If Not cfValidateSessionAndRedirectLogon(apSpec) Then
        Exit Sub 'リダイレクトされたので終了
    End If

    apstrComType        = Trim(Session("ComType"))
    aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    apstrLogonUserId    = Trim(Session("LogonId"))

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    If Cstr(Session("Wk_ComType")) = CON_HONBU Then
        'Session("Wk_ComType") = 3 (本部ﾛｸﾞｲﾝ)　の場合、チェックするﾌﾟﾛｸﾞﾗﾑIDは 「THF010」
	    Call csCheckUseFunction("THF010")
    Else
        '上記以外の場合、ﾁｪｯｸするﾌﾟﾛｸﾞﾗﾑIDは 「THF020」
	'発注状況一覧から遷移時は、チェック不要
	If Request("hidWorkCreateDateTime_THF100") = "" THEN
	    Call csCheckUseFunction("THF020")
	End If
    End If
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_SEARCH
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If

	'--------------------------------------------------
	' 遷移元画面からの引継値取得
	'--------------------------------------------------
    'DBのデータをセットする場合があるのでmeisai.vbsで実施

	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then

        If Not cfValidateLoginStatus() Then
            Call cfCloseDatabase
            Exit Sub 'リダイレクトされたので終了
        End If

		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
				apstrTitle = "発注入力"
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select

End Function


%>
