<!-- shokuzai_shonin_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言

Sub asInitialize_ShokuzaiShonin()
'************************************************************************
'*  関数名      : Function asInitialize_ShokuzaiShonin()
'*  機能概要    : 食材承認画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xTemp
    Dim xResultCode
	
    Call csCollectOperationLog("初期表示(食材承認)[食材CD:" & cfRequestToCStr("hidKigyoShokuzaiCd") & "]")
	Call csOutputLogDebug("asInitialize_ShokuzaiShonin(shokuzai_shonin_vbs.asp)", "食材承認画面", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmf430】前画面からの引継値を取得
	'--------------------------------------------------
	aplngKigyoCd			 = cfRequestToCLng("hidKigyoCd", 0)		'※既存実装継承で引き継ぐが使用予定なし
	apstrKigyoShokuzaiCd	 = cfRequestToCStr("hidKigyoShokuzaiCd")
	aplngShiiresakiCd		 = cfRequestToCLng("hidShiiresakiCd", 0)
	apstrGyoshaShokuzaiCd	 = cfRequestToCStr("hidGyoshaShokuzaiCd")
	aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	apintTankaFlg			 = cfRequestToCInt("hidTankaFlg", 0)
	apintReadOnly			 = cfRequestToCInt("hidReadOnly", 0)
	apintDataMode			 = cfRequestToCInt("hidDataMode", 0)
	apintDefaultDataMode	 = cfRequestToCInt("hidDefaultDataMode", 0) '初期表示時のデータモード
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
	'[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ、小分け入力利用区分を取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl,apintKowakeNyuryokuRiyouKubun)) Then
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
	'店舗単価強制自動反映区分を取得
	If Not(afGetKigyoShiiresakiData(apintForceReflectTenpoTankaKubun)) Then
		Exit Sub
	End If
	'食材親CD使用フラグを確認(※自身が食材親なら親CD設定不可)
	If Not(afValidate_EnableShokuzaiOyaCd(apblnEnableShokuzaiOyaCd)) Then
		Exit Sub
	End If
	
	
	'--------------------------------------------------
	'【tmf430】食材データを取得
	'--------------------------------------------------
	If cfRequestToCInt("hidIsReturn", 0) = 1 Then
		'確認画面で戻る押下時
		Call asInitializeParametersByHid()
		If Not(afGetOptionalShiiresakiHaisouPatternName(aplngShiiresakiCd, apstrOptionalHaisouPattern, apstrOptionalHaisouPatternName)) Then
			Exit Sub
		End If
		If Not(afGetOptionalHaisouPatternName(apstrHonbuOptionalHaisouPattern, apstrHonbuOptionalHaisouPatternName)) Then
			Exit Sub
		End If
		'FDB関連データを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetFDBData()) Then
			Exit Sub
		End If
	Else
		'企業食材データを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetKigyoShokuzaiData(aplngShokuzaiId)) Then
			Exit Sub
		End If
		'M_業者企業食材_承認履歴のステータスチェック
		If Not(afGetShoninStatus(aplngShokuzaiId, xTemp)) Then
			Exit Sub
		End If
		Select Case xTemp
		Case P_CON_SHONIN_STATUS_APPLY_NEW, P_CON_SHONIN_STATUS_APPLY_UPDATE
			'未承認
		Case P_CON_SHONIN_STATUS_REJECTED_NEW, P_CON_SHONIN_STATUS_REJECTED_UPDATE
			'却下済
			apintDefault_ErrCd = 23
			Exit Sub
		Case Else
			'承認済
			apintDefault_ErrCd = 6
			Exit Sub
		End Select
		If apstrUpdateDate <> "" Then
			If apstrUpdateDate <= apstrKigyoHaneiDate Then
				'修正日付≦企業反映日付⇒他のユーザにより更新済み
				apintDefault_ErrCd = 6
				Exit Sub
			End If
		End If
		If IsNull(apintDaiBunruiCd) Then	'（※VM_企業食材一覧.大分類CD＝M_企業食材.大分類CDのため、大分類CDがNULL＝M_企業食材無し）
			apintDataMode = DATA_INS_INS		'新規モード
			apintDefaultDataMode = DATA_INS_INS '初期表示時のデータモード(戻る押下時対応)
			If Not(apRegistRule Is Nothing) Then
				apstrKigyoShokuzaiCdPrefix = apRegistRule.KigyoShokuzaiCdPrefix
				If InStr(apstrKigyoShokuzaiCd, apstrKigyoShokuzaiCdPrefix) = 1 Then
					apstrKigyoShokuzaiCdSuffix = Mid(apstrKigyoShokuzaiCd, Len(apstrKigyoShokuzaiCdPrefix) + 1)
				Else
					apstrKigyoShokuzaiCdSuffix = apstrKigyoShokuzaiCd
				End If
			End If
		Else
			Select Case apintUseKubun
			Case 0
				apintDataMode = DATA_INS_UPD		'新規モード(新仕入先)
	    		apintDefaultDataMode = DATA_INS_UPD '初期表示時のデータモード(戻る押下時対応)
			Case 1
				apintDataMode = DATA_UPD_OLD		'更新モード(旧仕入先)
    			apintDefaultDataMode = DATA_UPD_OLD '初期表示時のデータモード(戻る押下時対応)
			End Select
		End If
		'業者食材データを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetGyoshaShokuzaiData(aplngShokuzaiId, apintDataMode)) Then
			Exit Sub
		End If
		'FDB関連データを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetFDBData()) Then
			Exit Sub
		End If
		'仕入先追加配送パターンを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetShiiresakiOptionalHaisouPattern(aplngShokuzaiId)) Then
			Exit Sub
		End If
		'配送部門追加配送パターンを取得(取得値はモジュールグローバル変数に設定)
		If Not(afGetHonbuOptionalHaisouPattern(aplngShokuzaiId, apstrKigyoShokuzaiCd)) Then
			Exit Sub
		End If
		
		apblnModifyData = False
		apstrOldKigyoShokuzaiName = apstrCurrent_KigyoShokuzaiName
		apstrOldKigyoShokuzaiKanaName = apstrCurrent_KigyoShokuzaiKanaName
		apintOldHaisouPatternCd = apintHaisouPatternCd
		apstrOldOptionalHaisouPattern = apstrOptionalHaisouPattern
		apintOldHonbuHaisouPatternCd = apintHonbuHaisouPatternCd
		apstrOldHonbuOptionalHaisouPattern = apstrHonbuOptionalHaisouPattern
		apblnExistNewForReflect = (apstrNewTankaBeginDate <> P_CON_DATE_ALL_9)
	End If
	
	
	'--------------------------------------------------
	'【tmf430】導出値を取得
	'--------------------------------------------------
	If apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
		apblnEnableKikaku = True
	Else
		If apRegistRule.IsKigyoKikakuInin() Then
			apblnEnableKikaku = True
		Else
			'企業規格委任マスタ存在チェックにより規格編集可否フラグを取得
			If Not(afSelectExistKigyoKikakuInin(apblnEnableKikaku)) Then
				Exit Sub
			End If
		End If
	End If
	apblnExistKigyoShokuzaiCd = (apintDataMode <> DATA_INS_INS)
	apblnShowShokuzaiBunrui = (apintDataMode <> DATA_INS_INS And apintGyoshaIninFlg = 1)
	apcurOldTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
	apcurNewTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
	apcurCurrent_OldTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
	apcurCurrent_NewTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
	If apintHaisouBumonIdx = 9999 Then
		apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU
	End If
	If apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU Then
		apintHaisouBumonIdx = 9999
	End If
	If Not(afGetDaiBunruiName(apintDaiBunruiCd, apstrDaiBunruiName)) Then
		Exit Sub
	End If
	If Not(afGetChuBunruiName(apintDaiBunruiCd, apintChuBunruiCd, apstrChuBunruiName)) Then
		Exit Sub
	End If
	If apblnShowShokuzaiBunrui Then
		If Not(afGetDaiBunruiName(apintCurrent_DaiBunruiCd, apstrCurrent_DaiBunruiName)) Then
			Exit Sub
		End If
		If Not(afGetChuBunruiName(apintCurrent_DaiBunruiCd, apintCurrent_ChuBunruiCd, apstrCurrent_ChuBunruiName)) Then
			Exit Sub
		End If
	End If
	If Not(afGetShiiresakiName(aplngShiiresakiCd, apstrShiiresakiName)) Then
		Exit Sub
	End If
	If Not(afGetShiiresakiHaisouPatternName(aplngShiiresakiCd, apintHaisouPatternCd, apstrHaisouPatternName)) Then
		Exit Sub
	End If
	If Not(afGetHaisouPatternName(apintHonbuHaisouPatternCd, apstrHonbuHaisouPatternName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintHacchuTani, apstrHacchuTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintCurrent_HacchuTani, apstrCurrent_HacchuTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintTankaTani, apstrTankaTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintCurrent_TankaTani, apstrCurrent_TankaTaniName)) Then
		Exit Sub
	End If
	If apblnEnableTanka_2 Then
		apcurOldTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		apcurNewTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		apcurCurrent_OldTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		apcurCurrent_NewTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
		If Not(afGetTaniName(apintHacchuTani_2, apstrHacchuTaniName_2)) Then
			Exit Sub
		End If
		If Not(afGetTaniName(apintCurrent_HacchuTani_2, apstrCurrent_HacchuTaniName_2)) Then
			Exit Sub
		End If
	End If
	If apblnEnableTanka_3 Then
		apcurOldTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
		apcurNewTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
		apcurCurrent_OldTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
		apcurCurrent_NewTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
		If Not(afGetTaniName(apintHacchuTani_3, apstrHacchuTaniName_3)) Then
			Exit Sub
		End If
		If Not(afGetTaniName(apintCurrent_HacchuTani_3, apstrCurrent_HacchuTaniName_3)) Then
			Exit Sub
		End If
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
		Call csOutputLogDebug("asInitialize_ShokuzaiShonin(shokuzai_shonin_vbs.asp)", "食材中分類リスト", apblnConst_DebugMode)
	End If
	
	'仕入先配送パターンリストの存在チェック
	If Not cfIsExistShiiresakiHaisouPatternList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_ShokuzaiShonin(shokuzai_shonin_vbs.asp)", "仕入先配送パターンリスト", apblnConst_DebugMode)
	End If
	
	
	'--------------------------------------------------
	'【tmf430】セレクトボックス用データ取得
	'--------------------------------------------------
	'仕入先データ取得
	If Not afGetShiiresakiDataList(aparrShiiresakiTbl, apintShiiresakiCnt) Then
        If apintDefault_ErrCd = 8 Then
            apintDefault_ErrCd = 0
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
		Call csOutputLogDebug("asInitialize_ShokuzaiShonin(shokuzai_shonin_vbs.asp)", "棚番リスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	'配送パターンデータ取得
	If Not afGetHaisouPatternDataList(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
		Call csOutputLogDebug("asInitialize_ShokuzaiShonin(shokuzai_shonin_vbs.asp)", "配送パターンリスト", apblnConst_DebugMode)
		Exit Sub
	End If
	
	
End Sub
%>
