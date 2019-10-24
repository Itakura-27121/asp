<!-- kigyo_shokuzai_new_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	

Sub asInitialize_KigyoShokuzaiNew()
'************************************************************************
'*  関数名      : Function asInitialize_KigyoShokuzaiNew()
'*  機能概要    : 企業食材マスタ(新規登録)画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xResultCode
    Call csCollectOperationLog("初期表示(企業食材マスタ)[新規登録]")
	Call csOutputLogDebug("asInitialize_KigyoShokuzaiNew(kigyo_shokuzai_new_vbs.asp)", "企業食材マスタ(新規登録)画面", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmf430】前画面からの引継値を取得
	'--------------------------------------------------
	aplngKigyoCd			 = cfRequestToCLng("hidKigyoCd", 0)		'※既存実装継承で引き継ぐが使用予定なし
	aplngShiiresakiCd		 = 0
	aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	apintShokuzaiStatus		 = cfRequestToCInt("hidShokuzaiStatus", 0)
	apintTankaFlg			 = cfRequestToCInt("hidTankaFlg", 0)
	apintReadOnly			 = cfRequestToCInt("hidReadOnly", 0)
	apintDataMode			 = cfRequestToCInt("hidDataMode", 0)
	apintMaxCount			 = cfTryCInt(Request.Cookies("DisplayCount"), P_CON_MAX_COUNT_DEFAULT)
	apstrCurrentDateTime = cfSetDatetime()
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
	'[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ、小分け入力利用区分を取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl,apintKowakeNyuryokuRiyouKubun)) Then
		Exit Sub
	End If
	'食材登録ルールマスタデータを取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Exit Sub
	End If
 
	
	'--------------------------------------------------
	'【tmf430】食材データを取得
	'--------------------------------------------------
	If cfRequestToCInt("hidIsReturn", 0) = 1 Then
		'確認画面で戻る押下時
		Call asInitializeParametersByHid()
	Else
		'デフォルト値で初期化
		apstrKigyoShokuzaiCd				 = ""
		apstrShokuzaiOyaCd					 = ""
		apstrKigyoShokuzaiName				 = cfIif(apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB, Left(cfRequestToCStr("hidFdbMakerName") & cfRequestToCStr("hidFdbShohinName"), 25), "")
		apstrKigyoShokuzaiKanaName			 = cfIif(apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB, Left(cfRequestToCStr("hidFdbShohinNameKana"), 30), "")
		apintHanseihinKubun					 = P_CON_HANSEIHIN_KUBUN_SHOKUZAI
		apstrUsableDateFrom					 = Left(apstrCurrentDateTime, 10)
		apstrUsableDateTo					 = P_CON_DATE_ALL_9
		apintDaiBunruiCd					 = 0
		apintChuBunruiCd					 = 0
		apintShiireKubun					 = P_CON_SHIIRE_KUBUN_SHIIRE
		apintKeihiKubun						 = P_CON_KEIHI_KUBUN_SHIIRE
		apintShohinInfoKanriKubun            = P_CON_SHOHININFO_KANRI_KUBUN_COVERED
		apintTanabanCd						 = 0
		apintShohinKubun					 = P_CON_SHOHIN_KUBUN_NB
		apstrJishaKanriKoumoku				 = ""
		apintLossKanriTaishoKubun			 = P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI
		apintKowakeTaishoKubun			 	 = P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED
		
		aplngShiiresakiCd					 = 0
		apstrGyoshaShokuzaiCd				 = ""
		apstrGyoshaShokuzaiName				 = ""
		apstrGyoshaShokuzaiKanaName			 = ""
		apstrKikakuName						 = ""
		apstrKikakuKanaName					 = ""
		apintHaisouPatternCd				 = 0
		apstrOptionalHaisouPattern			 = ""
		apintOldHaisouPatternCd				 = 0
		apstrOldOptionalHaisouPattern		 = ""
		apintOldHonbuHaisouPatternCd		 = 0
		apstrOldHonbuOptionalHaisouPattern	 = ""
		
		apintTankaTani						 = 0
		apintDecimalHacchu					 = P_CON_DECIMAL_HACCHU_TRUE
		apintTaxKubun						 = P_CON_TAX_KUBUN_SOTOZEI
		apintHacchuKubun					 = P_CON_HACCHU_KUBUN_NORMAL
		apintButsuryuKubun					 = P_CON_BUTSURYU_CHOKUSOU
		apintShokuchiKubun					 = P_CON_SHOKUCHI_KUBUN_IPPAN
		apintSoubahinKubun					 = P_CON_SOUBAHIN_KUBUN_NORMAL
		apintShiiresakiHacchuKubun			 = P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT
		
		apstrNewHanseihinBeginDate			 = P_CON_DATE_ALL_9
		apstrHanseihinUsableBeginDateFrom 	 = P_CON_DATE_ALL_9
		apstrHanseihinUsableBeginDateTo		 = P_CON_DATE_ALL_9
		apcurOldHanseihinGenka				 = 0
		apcurNewHanseihinGenka				 = 0
		
		apintChouriTani						 = 0
		apcurChouriRate						 = 1
		apcurHaikiRate						 = 0
		
		apintHaisouKubun					 = P_CON_HAISOU_KUBUN_TOKUTEI_HAISOU
		apintHaisouBumonIdx					 = 0
		apintHonbuHaisouPatternCd			 = 0
		apstrHonbuOptionalHaisouPattern		 = ""
		apintHonbuHacchuTani				 = 0
		apcurHonbuHacchuIrisu				 = 1
		apintHonbuZaikoTani					 = 0
		apstrNewFurikaeTankaBeginDate		 = P_CON_DATE_ALL_9
		apcurOldFurikaeTanka				 = 0
		apintOldFurikaeTankaTekiyouKubun	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurNewFurikaeTanka				 = 0
		apintNewFurikaeTankaTekiyouKubun	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		
		apstrCurrent_UsableDateFrom			 = ""
		apstrCurrent_UsableDateTo			 = P_CON_DATE_ALL_9
		
		apblnModifyData						 = True
		apcurOldHonbuBaika					 = 0
		apcurOldTenpoBaika					 = 0
		apintOldTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apstrNewTankaBeginDate				 = P_CON_DATE_ALL_9
		apstrOld_NewTankaBeginDate			 = ""
		apcurNewHonbuBaika					 = 0
		apcurNewTenpoBaika					 = 0
		apintNewTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintHacchuTani						 = 0
		apcurHacchuIrisu					 = 1
		apcurPrevOldHonbuBaika				 = 0
		apcurPrevOldTenpoBaika				 = 0
		apstrPrevNewTankaBeginDate			 = P_CON_DATE_ALL_9
		apcurPrevNewHonbuBaika				 = 0
		apcurPrevNewTenpoBaika				 = 0
		
		apblnEnableTanka_2					 = False
		apcurOldHonbuBaika_2				 = 0
		apcurOldTenpoBaika_2				 = 0
		apintOldTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurNewHonbuBaika_2				 = 0
		apcurNewTenpoBaika_2				 = 0
		apintNewTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintHacchuTani_2					 = 0
		apcurHacchuIrisu_2					 = 1
		apcurPrevOldHonbuBaika_2			 = 0
		apcurPrevOldTenpoBaika_2			 = 0
		apcurPrevNewHonbuBaika_2			 = 0
		apcurPrevNewTenpoBaika_2			 = 0
		
		apblnEnableTanka_3					 = False
		apcurOldHonbuBaika_3				 = 0
		apcurOldTenpoBaika_3				 = 0
		apintOldTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurNewHonbuBaika_3				 = 0
		apcurNewTenpoBaika_3				 = 0
		apintNewTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintHacchuTani_3					 = 0
		apcurHacchuIrisu_3					 = 1
		apcurPrevOldHonbuBaika_3			 = 0
		apcurPrevOldTenpoBaika_3			 = 0
		apcurPrevNewHonbuBaika_3			 = 0
		apcurPrevNewTenpoBaika_3			 = 0
		
		apcurCurrent_OldHonbuBaika					 = 0
		apcurCurrent_OldTenpoBaika					 = 0
		apintCurrent_OldTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apstrCurrent_NewTankaBeginDate				 = P_CON_DATE_ALL_9
		apcurCurrent_NewHonbuBaika					 = 0
		apcurCurrent_NewTenpoBaika					 = 0
		apintCurrent_NewTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintCurrent_HacchuTani						 = 0
		apcurCurrent_HacchuIrisu					 = 1
		apcurCurrent_PrevOldHonbuBaika				 = 0
		apcurCurrent_PrevOldTenpoBaika				 = 0
		apstrCurrent_PrevNewTankaBeginDate			 = P_CON_DATE_ALL_9
		apcurCurrent_PrevNewHonbuBaika				 = 0
		apcurCurrent_PrevNewTenpoBaika				 = 0
		
		apcurCurrent_OldHonbuBaika_2				 = 0
		apcurCurrent_OldTenpoBaika_2				 = 0
		apintCurrent_OldTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurCurrent_NewHonbuBaika_2				 = 0
		apcurCurrent_NewTenpoBaika_2				 = 0
		apintCurrent_NewTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintCurrent_HacchuTani_2					 = 0
		apcurCurrent_HacchuIrisu_2					 = 1
		apcurCurrent_PrevOldHonbuBaika_2			 = 0
		apcurCurrent_PrevOldTenpoBaika_2			 = 0
		apcurCurrent_PrevNewHonbuBaika_2			 = 0
		apcurCurrent_PrevNewTenpoBaika_2			 = 0
		
		apcurCurrent_OldHonbuBaika_3				 = 0
		apcurCurrent_OldTenpoBaika_3				 = 0
		apintCurrent_OldTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurCurrent_NewHonbuBaika_3				 = 0
		apcurCurrent_NewTenpoBaika_3				 = 0
		apintCurrent_NewTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apintCurrent_HacchuTani_3					 = 0
		apcurCurrent_HacchuIrisu_3					 = 1
		apcurCurrent_PrevOldHonbuBaika_3			 = 0
		apcurCurrent_PrevOldTenpoBaika_3			 = 0
		apcurCurrent_PrevNewHonbuBaika_3			 = 0
		apcurCurrent_PrevNewTenpoBaika_3			 = 0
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
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiNew(kigyo_shokuzai_new_vbs.asp)", "食材中分類リスト", apblnConst_DebugMode)
	End If
	
	'仕入先配送パターンリストの存在チェック
	If Not cfIsExistShiiresakiHaisouPatternList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiNew(kigyo_shokuzai_new_vbs.asp)", "仕入先配送パターンリスト", apblnConst_DebugMode)
	End If
	
	
	'--------------------------------------------------
	'【tmf430】セレクトボックス用データ取得
	'--------------------------------------------------
	'仕入先データ取得
	If Not afGetShiiresakiDataList(aparrShiiresakiTbl, apintShiiresakiCnt) Then
		'「仕入先マスタが登録されていません。」にはしない。半製品のみ登録可能にする。
        If apintDefault_ErrCd = 8 Then
            apintDefault_ErrCd = 0
    		apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN
        Else
            Exit Sub
        End If
	End If
	
	'単位データ取得
	If Not afGetTaniDataList(aparrTaniTbl, apintTaniCnt) Then
		Exit Sub
	End If
	
	'棚番データ取得
	If Not afGetTanabanDataList(aparrTanabanTbl, apintTanabanCnt) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiNew(kigyo_shokuzai_new_vbs.asp)", "棚番リスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	'配送パターンデータ取得
	If Not afGetHaisouPatternDataList(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
		Call csOutputLogDebug("asInitialize_KigyoShokuzaiNew(kigyo_shokuzai_new_vbs.asp)", "配送パターンリスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	
End Sub
%>
