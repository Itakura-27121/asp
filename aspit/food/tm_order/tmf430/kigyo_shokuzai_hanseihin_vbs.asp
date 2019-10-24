<!-- kigyo_shokuzai_hanseihin_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	

Sub asInitialize_KigyoShokuzaiHanseihin()
'************************************************************************
'*  関数名      : Function asInitialize_KigyoShokuzaiHanseihin()
'*  機能概要    : 企業食材マスタ(半製品)画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
    Dim xResultCode
    Dim xDummy	
    Call csCollectOperationLog("初期表示(企業食材マスタ)[食材CD:" & cfRequestToCStr("hidKigyoShokuzaiCd") & "]")
	Call csOutputLogDebug("asInitialize_KigyoShokuzaiHanseihin(kigyo_shokuzai_hanseihin_vbs.asp)", "企業食材マスタ(半製品)画面", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmf430】前画面からの引継値を取得
	'--------------------------------------------------
	aplngKigyoCd			 = cfRequestToCLng("hidKigyoCd", 0)		'※既存実装継承で引き継ぐが使用予定なし
	apstrKigyoShokuzaiCd	 = cfRequestToCStr("hidKigyoShokuzaiCd")
	aplngShiiresakiCd		 = 0
	apstrGyoshaShokuzaiCd	 = ""
	aplngShokuzaiId			 = 0
	apintShokuzaiStatus		 = 0
	apintReadOnly			 = cfRequestToCInt("hidReadOnly", 0)
	apintMaxCount			 = cfTryCInt(Request.Cookies("DisplayCount"), P_CON_MAX_COUNT_DEFAULT)
	apstrWorkCreateDate = cfSetDatetime()
	
	
	'--------------------------------------------------
	'【tmf430】起点日の取得
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	
	'--------------------------------------------------
	'【tmf430】マスタデータの取得
	'--------------------------------------------------
	'使用食材設定区分、食の安心情報サービス使用区分を取得
	If Not(afGetKigyoShuseiData(apintShiyouShokuzaiSetteiKubun, apintUseSafetyFoodKubun)) Then
		Exit Sub
	End If
	'食材特殊フォーマット使用フラグ、食材親CD使用フラグを取得
	If Not(afGetHacchuKihonData(apintSpecialFormatKubun, apblnEnableShokuzaiOyaCd)) Then
		Exit Sub
	End If
	'食材登録ルールマスタデータを取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Exit Sub
	End If
	'N価使用区分を取得
	If Not(afGetTorihikisetteiData(apblnUseNKaKubun)) Then
		Exit Sub
	End If
	'食材親CD使用フラグを上書き
	apblnEnableShokuzaiOyaCd = False
	
	
	'--------------------------------------------------
	'【tmf430】食材データを取得
	'--------------------------------------------------
	If cfRequestToCInt("hidIsReturn", 0) = 1 Then
		'確認画面で戻る押下時
		Call asInitializeParametersByHid()
	Else
		Call asInitializeParametersByHid()
		apblnModifyData = False
		'企業食材データ(半製品)を取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetKigyoShokuzaiHanseihinData(apstrKigyoShokuzaiCd)) Then
			Exit Sub
		End If
		'配送部門追加配送パターンを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetHonbuOptionalHaisouPattern(aplngShokuzaiId, apstrKigyoShokuzaiCd)) Then
			apintDefault_ErrCd = 5
			Exit Sub
		End If
		
		apintOldHaisouPatternCd = 0
		apstrOldOptionalHaisouPattern = ""
		apintOldHonbuHaisouPatternCd = apintHonbuHaisouPatternCd
		apstrOldHonbuOptionalHaisouPattern = apstrHonbuOptionalHaisouPattern
	End If
	
	
	'--------------------------------------------------
	'【tmf430】導出値を取得
	'--------------------------------------------------
	If apintHaisouBumonIdx = 9999 Then
		apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU
	End If
	If apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU Then
		apintHaisouBumonIdx = 9999
	End If
	
	
	'--------------------------------------------------
	'【tmf430】ワーク作成・ワークデータ取得
	'--------------------------------------------------
	If cfRequestToCInt("hidIsReturn", 0) = 0 Then
		If Not(afCreateWork(apstrWorkCreateDate)) Then
			Exit Sub
		End If
	End If

	apintSearchResult = afGetWorkDataList(aparrShokuzaiUseTbl, apintShokuzaiUseCnt, aplngRcdNumber, _
										  0, _
										  apintMaxCount, _
										  apstrWorkCreateDate)
	Select Case apintSearchResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
    Case SQL_DATA_DEL
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select
	
	'--------------------------------------------------
	'【tmf430】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'食材中分類リストの存在チェック
	If Not cfIsExistShokuzaiChuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiHanseihin(kigyo_shokuzai_hanseihin_vbs.asp)", "食材中分類リスト", apblnConst_DebugMode)
	End If
	
	
	'--------------------------------------------------
	'【tmf430】セレクトボックス用データ取得
	'--------------------------------------------------
	'単位データ取得
	If Not afGetTaniDataList(aparrTaniTbl, apintTaniCnt) Then
		Exit Sub
	End If
	
	'棚番データ取得
	If Not afGetTanabanDataList(aparrTanabanTbl, apintTanabanCnt) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiHanseihin(kigyo_shokuzai_hanseihin_vbs.asp)", "棚番リスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	'配送パターンデータ取得
	If Not afGetHaisouPatternDataList(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiHanseihin(kigyo_shokuzai_hanseihin_vbs.asp)", "配送パターンリスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	
End Sub
%>
