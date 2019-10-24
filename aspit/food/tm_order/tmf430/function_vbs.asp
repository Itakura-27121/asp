<!-- function_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : function_vbs.asp
'*  機能概要    : default_vbs.aspから６画面で共通に使用する関数を分離
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'*              : Rev 18.7.23  【保守対応】タイムアウト対応 (loop join 追加) by tamura
'************************************************************************


Sub asInitializeParametersByHid()
'************************************************************************
'*  関数名      : Sub asInitializeParametersByHid
'*  機能概要    : Request("hidXxxxx")からのモジュール変数初期化処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Call csOutputLogDebug("asInitializeParametersByHid(function_vbs.asp)", "", apblnConst_DebugMode)
	apstrKigyoShokuzaiCd				 = cfRequestToCStr("hidKigyoShokuzaiCd")
	apstrKigyoShokuzaiCdPrefix			 = cfRequestToCStr("hidKigyoShokuzaiCdPrefix")
	apstrKigyoShokuzaiCdSuffix			 = cfRequestToCStr("hidKigyoShokuzaiCdSuffix")
	apstrShokuzaiOyaCd					 = cfRequestToCStr("hidShokuzaiOyaCd")
	apstrOldKigyoShokuzaiName			 = cfRequestToCStr("hidOldKigyoShokuzaiName")
	apstrKigyoShokuzaiName				 = cfRequestToCStr("hidKigyoShokuzaiName")
	apstrOldKigyoShokuzaiKanaName		 = cfRequestToCStr("hidOldKigyoShokuzaiKanaName")
	apstrKigyoShokuzaiKanaName			 = cfRequestToCStr("hidKigyoShokuzaiKanaName")
	apintHanseihinKubun					 = cfRequestToCInt("hidHanseihinKubun", P_CON_HANSEIHIN_KUBUN_SHOKUZAI)
	apstrUsableDateFrom					 = cfRequestToCStr("hidUsableDateFrom")
	apstrUsableDateTo					 = cfRequestToCStr("hidUsableDateTo")
	apintDaiBunruiCd					 = cfRequestToCInt("hidDaiBunruiCd", 0)
	apintChuBunruiCd					 = cfRequestToCInt("hidChuBunruiCd", 0)
	apintShiireKubun					 = cfRequestToCInt("hidShiireKubun", P_CON_SHIIRE_KUBUN_SHIIRE)
	apintKeihiKubun						 = cfRequestToCInt("hidKeihiKubun", P_CON_KEIHI_KUBUN_SHIIRE)
	apintShohinInfoKanriKubun			 = cfRequestToCInt("hidShohinInfoKanriKubun", P_CON_SHOHININFO_KANRI_KUBUN_COVERED)
	apintTanabanCd						 = cfRequestToCInt("hidTanabanCd", 0)
	apintShohinKubun					 = cfRequestToCInt("hidShohinKubun", P_CON_SHOHIN_KUBUN_NB)
	apstrJishaKanriKoumoku				 = cfRequestToCStr("hidJishaKanriKoumoku")
	apintLossKanriTaishoKubun			 = cfRequestToCInt("hidLossKanriTaishoKubun", P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI)
    apintKowakeTaishoKubun			     = cfRequestToCInt("hidKowakeTaishoKubun", P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED)
	
	aplngShiiresakiCd					 = cfRequestToCLng("hidShiiresakiCd", 0)
	apstrGyoshaShokuzaiCd				 = cfRequestToCStr("hidGyoshaShokuzaiCd")
	apstrGyoshaShokuzaiName				 = cfRequestToCStr("hidGyoshaShokuzaiName")
	apstrGyoshaShokuzaiKanaName			 = cfRequestToCStr("hidGyoshaShokuzaiKanaName")
	apstrKikakuName						 = cfRequestToCStr("hidKikakuName")
	apstrKikakuKanaName					 = cfRequestToCStr("hidKikakuKanaName")
	apintHaisouPatternCd				 = cfRequestToCInt("hidHaisouPatternCd", 0)
	apstrOptionalHaisouPattern			 = cfRequestToCStr("hidOptionalHaisouPattern")
	apintOldHaisouPatternCd				 = cfRequestToCInt("hidOldHaisouPatternCd", 0)
	apstrOldOptionalHaisouPattern		 = cfRequestToCStr("hidOldOptionalHaisouPattern")
	
	apblnModifyData						 = (cfRequestToCInt("hidModifyData", 0) = 1)
	apintTankaTani						 = cfRequestToCInt("hidTankaTani", 0)
	apintDecimalHacchu					 = cfRequestToCInt("hidDecimalHacchu", P_CON_DECIMAL_HACCHU_TRUE)
	apintTaxKubun						 = cfRequestToCInt("hidTaxKubun", P_CON_TAX_KUBUN_SOTOZEI)
	apintHacchuKubun					 = cfRequestToCInt("hidHacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
	apintButsuryuKubun					 = cfRequestToCInt("hidButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
	apintShokuchiKubun					 = cfRequestToCInt("hidShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
	apintSoubahinKubun					 = cfRequestToCInt("hidSoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
	apintShiiresakiHacchuKubun			 = cfRequestToCInt("hidShiiresakiHacchuKubun", P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT)
	apintGyoshaIninFlg					 = cfRequestToCInt("hidGyoshaIninFlg", 0)
	
	apstrNewHanseihinBeginDate			 = cfRequestToCStr("hidNewHanseihinBeginDate")
	apstrHanseihinUsableBeginDateFrom	 = cfRequestToCStr("hidHanseihinUsableBeginDateFrom")
	apstrHanseihinUsableBeginDateTo		 = cfRequestToCStr("hidHanseihinUsableBeginDateTo")
	apcurOldHanseihinGenka				 = cfRequestToCCur("hidOldHanseihinGenka", 0)
	apcurNewHanseihinGenka				 = cfRequestToCCur("hidNewHanseihinGenka", 0)
	
	apstrWorkCreateDate					 = cfRequestToCStr("hidWorkCreateDate")
	
	apintChouriTani						 = cfRequestToCInt("hidChouriTani", 0)
	apcurChouriRate						 = cfRequestToCCur("hidChouriRate", 1)
	apcurHaikiRate						 = cfRequestToCCur("hidHaikiRate", 0)
	
	apintHaisouKubun					 = cfRequestToCInt("hidHaisouKubun", P_CON_HAISOU_KUBUN_TOKUTEI_HAISOU)
	apintHaisouBumonIdx					 = cfRequestToCInt("hidHaisouBumon", 0)
	apintHonbuHaisouPatternCd			 = cfRequestToCInt("hidHonbuHaisouPatternCd", 0)
	apstrHonbuOptionalHaisouPattern		 = cfRequestToCStr("hidHonbuOptionalHaisouPattern")
	apintOldHonbuHaisouPatternCd		 = cfRequestToCInt("hidOldHonbuHaisouPatternCd", 0)
	apstrOldHonbuOptionalHaisouPattern	 = cfRequestToCStr("hidOldHonbuOptionalHaisouPattern")
	apintHonbuHacchuTani				 = cfRequestToCInt("hidHonbuHacchuTani", 0)
	apcurHonbuHacchuIrisu				 = cfRequestToCCur("hidHonbuHacchuIrisu", 1)
	apintHonbuZaikoTani					 = cfRequestToCInt("hidHonbuZaikoTani", 0)
	apstrNewFurikaeTankaBeginDate		 = cfRequestToCStr("hidNewFurikaeTankaBeginDate")
	apcurOldFurikaeTanka				 = cfRequestToCCur("hidOldFurikaeTanka", 0)
	apintOldFurikaeTankaTekiyouKubun	 = cfRequestToCInt("hidOldFurikaeTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurNewFurikaeTanka				 = cfRequestToCCur("hidNewFurikaeTanka", 0)
	apintNewFurikaeTankaTekiyouKubun	 = cfRequestToCInt("hidNewFurikaeTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	
	apstrCurrent_KigyoShokuzaiName		 = cfRequestToCStr("hidCurrent_KigyoShokuzaiName")
	apstrCurrent_KigyoShokuzaiKanaName	 = cfRequestToCStr("hidCurrent_KigyoShokuzaiKanaName")
	apstrCurrent_UsableDateFrom			 = cfRequestToCStr("hidCurrent_UsableDateFrom")
	apstrCurrent_UsableDateTo			 = cfRequestToCStr("hidCurrent_UsableDateTo")
	apintCurrent_DaiBunruiCd			 = cfRequestToCInt("hidCurrent_DaiBunruiCd", 0)
	apintCurrent_ChuBunruiCd			 = cfRequestToCInt("hidCurrent_ChuBunruiCd", 0)
	apintCurrent_TankaTani				 = cfRequestToCInt("hidCurrent_TankaTani", 0)
	apintCurrent_DecimalHacchu			 = cfRequestToCInt("hidCurrent_DecimalHacchu", P_CON_DECIMAL_HACCHU_TRUE)
	apintCurrent_TaxKubun				 = cfRequestToCInt("hidCurrent_TaxKubun", P_CON_TAX_KUBUN_SOTOZEI)
	apintCurrent_HacchuKubun			 = cfRequestToCInt("hidCurrent_HacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
	apintCurrent_ButsuryuKubun			 = cfRequestToCInt("hidCurrent_ButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
	apintCurrent_ShokuchiKubun			 = cfRequestToCInt("hidCurrent_ShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
	apintCurrent_SoubahinKubun			 = cfRequestToCInt("hidCurrent_SoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
	
	apblnReflectTanka					 = (cfRequestToCInt("hidReflectTanka", 0) = 1)
	apcurOldHonbuBaika					 = cfRequestToCCur("hidOldHonbuBaika", 0)
	apcurOldTenpoBaika					 = cfRequestToCCur("hidOldTenpoBaika", 0)
	apintOldTenpoTankaTekiyouKubun		 = cfRequestToCInt("hidOldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apstrNewTankaBeginDate				 = cfRequestToCStr("hidNewTankaBeginDate")
	apstrOld_NewTankaBeginDate			 = cfRequestToCStr("hidOld_NewTankaBeginDate")
	apcurNewHonbuBaika					 = cfRequestToCCur("hidNewHonbuBaika", 0)
	apcurNewTenpoBaika					 = cfRequestToCCur("hidNewTenpoBaika", 0)
	apintNewTenpoTankaTekiyouKubun		 = cfRequestToCInt("hidNewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintHacchuTani						 = cfRequestToCInt("hidHacchuTani", 0)
	apcurHacchuIrisu					 = cfRequestToCCur("hidHacchuIrisu", 1)
	apstrShokuzaiBikou					 = cfRequestToCStr("hidShokuzaiBikou")
	apcurPrevOldHonbuBaika				 = cfRequestToCCur("hidPrevOldHonbuBaika", 0)
	apcurPrevOldTenpoBaika				 = cfRequestToCCur("hidPrevOldTenpoBaika", 0)
	apstrPrevNewTankaBeginDate			 = cfRequestToCStr("hidPrevNewTankaBeginDate")
	apcurPrevNewHonbuBaika				 = cfRequestToCCur("hidPrevNewHonbuBaika", 0)
	apcurPrevNewTenpoBaika				 = cfRequestToCCur("hidPrevNewTenpoBaika", 0)
	
	apblnEnableTanka_2					 = (cfRequestToCInt("hidEnableTanka_2", 0) = 1)
	apblnReflectTanka_2					 = (cfRequestToCInt("hidReflectTanka_2", 0) = 1)
	apcurOldHonbuBaika_2				 = cfRequestToCCur("hidOldHonbuBaika_2", 0)
	apcurOldTenpoBaika_2				 = cfRequestToCCur("hidOldTenpoBaika_2", 0)
	apintOldTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("hidOldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurNewHonbuBaika_2				 = cfRequestToCCur("hidNewHonbuBaika_2", 0)
	apcurNewTenpoBaika_2				 = cfRequestToCCur("hidNewTenpoBaika_2", 0)
	apintNewTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("hidNewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintHacchuTani_2					 = cfRequestToCInt("hidHacchuTani_2", 0)
	apcurHacchuIrisu_2					 = cfRequestToCCur("hidHacchuIrisu_2", 1)
	apstrShokuzaiBikou_2				 = cfRequestToCStr("hidShokuzaiBikou_2")
	apcurPrevOldHonbuBaika_2			 = cfRequestToCCur("hidPrevOldHonbuBaika_2", 0)
	apcurPrevOldTenpoBaika_2			 = cfRequestToCCur("hidPrevOldTenpoBaika_2", 0)
	apcurPrevNewHonbuBaika_2			 = cfRequestToCCur("hidPrevNewHonbuBaika_2", 0)
	apcurPrevNewTenpoBaika_2			 = cfRequestToCCur("hidPrevNewTenpoBaika_2", 0)
	
	apblnEnableTanka_3					 = (cfRequestToCInt("hidEnableTanka_3", 0) = 1)
	apblnReflectTanka_3					 = (cfRequestToCInt("hidReflectTanka_3", 0) = 1)
	apcurOldHonbuBaika_3				 = cfRequestToCCur("hidOldHonbuBaika_3", 0)
	apcurOldTenpoBaika_3				 = cfRequestToCCur("hidOldTenpoBaika_3", 0)
	apintOldTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("hidOldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurNewHonbuBaika_3				 = cfRequestToCCur("hidNewHonbuBaika_3", 0)
	apcurNewTenpoBaika_3				 = cfRequestToCCur("hidNewTenpoBaika_3", 0)
	apintNewTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("hidNewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintHacchuTani_3					 = cfRequestToCInt("hidHacchuTani_3", 0)
	apcurHacchuIrisu_3					 = cfRequestToCCur("hidHacchuIrisu_3", 1)
	apstrShokuzaiBikou_3				 = cfRequestToCStr("hidShokuzaiBikou_3")
	apcurPrevOldHonbuBaika_3			 = cfRequestToCCur("hidPrevOldHonbuBaika_3", 0)
	apcurPrevOldTenpoBaika_3			 = cfRequestToCCur("hidPrevOldTenpoBaika_3", 0)
	apcurPrevNewHonbuBaika_3			 = cfRequestToCCur("hidPrevNewHonbuBaika_3", 0)
	apcurPrevNewTenpoBaika_3			 = cfRequestToCCur("hidPrevNewTenpoBaika_3", 0)
	
	apblnExistNewForReflect				 = (cfRequestToCInt("hidExistNewForReflect", 0) = 1)
	
	apcurCurrent_OldHonbuBaika					 = cfRequestToCCur("hidCurrent_OldHonbuBaika", 0)
	apcurCurrent_OldTenpoBaika					 = cfRequestToCCur("hidCurrent_OldTenpoBaika", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun		 = cfRequestToCInt("hidCurrent_OldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apstrCurrent_NewTankaBeginDate				 = cfRequestToCStr("hidCurrent_NewTankaBeginDate")
	apcurCurrent_NewHonbuBaika					 = cfRequestToCCur("hidCurrent_NewHonbuBaika", 0)
	apcurCurrent_NewTenpoBaika					 = cfRequestToCCur("hidCurrent_NewTenpoBaika", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun		 = cfRequestToCInt("hidCurrent_NewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani						 = cfRequestToCInt("hidCurrent_HacchuTani", 0)
	apcurCurrent_HacchuIrisu					 = cfRequestToCCur("hidCurrent_HacchuIrisu", 1)
	apstrCurrent_ShokuzaiBikou					 = cfRequestToCStr("hidCurrent_ShokuzaiBikou")
	apcurCurrent_PrevOldHonbuBaika				 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika", 0)
	apcurCurrent_PrevOldTenpoBaika				 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika", 0)
	apstrCurrent_PrevNewTankaBeginDate			 = cfRequestToCStr("hidCurrent_PrevNewTankaBeginDate")
	apcurCurrent_PrevNewHonbuBaika				 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika", 0)
	apcurCurrent_PrevNewTenpoBaika				 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika", 0)
	
	apcurCurrent_OldHonbuBaika_2				 = cfRequestToCCur("hidCurrent_OldHonbuBaika_2", 0)
	apcurCurrent_OldTenpoBaika_2				 = cfRequestToCCur("hidCurrent_OldTenpoBaika_2", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("hidCurrent_OldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurCurrent_NewHonbuBaika_2				 = cfRequestToCCur("hidCurrent_NewHonbuBaika_2", 0)
	apcurCurrent_NewTenpoBaika_2				 = cfRequestToCCur("hidCurrent_NewTenpoBaika_2", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("hidCurrent_NewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani_2					 = cfRequestToCInt("hidCurrent_HacchuTani_2", 0)
	apcurCurrent_HacchuIrisu_2					 = cfRequestToCCur("hidCurrent_HacchuIrisu_2", 1)
	apstrCurrent_ShokuzaiBikou_2				 = cfRequestToCStr("hidCurrent_ShokuzaiBikou_2")
	apcurCurrent_PrevOldHonbuBaika_2			 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika_2", 0)
	apcurCurrent_PrevOldTenpoBaika_2			 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika_2", 0)
	apcurCurrent_PrevNewHonbuBaika_2			 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika_2", 0)
	apcurCurrent_PrevNewTenpoBaika_2			 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika_2", 0)
	
	apcurCurrent_OldHonbuBaika_3				 = cfRequestToCCur("hidCurrent_OldHonbuBaika_3", 0)
	apcurCurrent_OldTenpoBaika_3				 = cfRequestToCCur("hidCurrent_OldTenpoBaika_3", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("hidCurrent_OldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurCurrent_NewHonbuBaika_3				 = cfRequestToCCur("hidCurrent_NewHonbuBaika_3", 0)
	apcurCurrent_NewTenpoBaika_3				 = cfRequestToCCur("hidCurrent_NewTenpoBaika_3", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("hidCurrent_NewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani_3					 = cfRequestToCInt("hidCurrent_HacchuTani_3", 0)
	apcurCurrent_HacchuIrisu_3					 = cfRequestToCCur("hidCurrent_HacchuIrisu_3", 1)
	apstrCurrent_ShokuzaiBikou_3				 = cfRequestToCStr("hidCurrent_ShokuzaiBikou_3")
	apcurCurrent_PrevOldHonbuBaika_3			 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika_3", 0)
	apcurCurrent_PrevOldTenpoBaika_3			 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika_3", 0)
	apcurCurrent_PrevNewHonbuBaika_3			 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika_3", 0)
	apcurCurrent_PrevNewTenpoBaika_3			 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika_3", 0)
	
	apcurForPrevOldHonbuBaika		 = cfRequestToCCur("hidForPrevOldHonbuBaika", 0)
	apcurForPrevOldTenpoBaika		 = cfRequestToCCur("hidForPrevOldTenpoBaika", 0)
	apstrForPrevNewTankaBeginDate	 = cfRequestToCStr("hidForPrevNewTankaBeginDate")
	apcurForPrevNewHonbuBaika		 = cfRequestToCCur("hidForPrevNewHonbuBaika", 0)
	apcurForPrevNewTenpoBaika		 = cfRequestToCCur("hidForPrevNewTenpoBaika", 0)
	apcurForPrevOldHonbuBaika_2		 = cfRequestToCCur("hidForPrevOldHonbuBaika_2", 0)
	apcurForPrevOldTenpoBaika_2		 = cfRequestToCCur("hidForPrevOldTenpoBaika_2", 0)
	apcurForPrevNewHonbuBaika_2		 = cfRequestToCCur("hidForPrevNewHonbuBaika_2", 0)
	apcurForPrevNewTenpoBaika_2		 = cfRequestToCCur("hidForPrevNewTenpoBaika_2", 0)
	apcurForPrevOldHonbuBaika_3		 = cfRequestToCCur("hidForPrevOldHonbuBaika_3", 0)
	apcurForPrevOldTenpoBaika_3		 = cfRequestToCCur("hidForPrevOldTenpoBaika_3", 0)
	apcurForPrevNewHonbuBaika_3		 = cfRequestToCCur("hidForPrevNewHonbuBaika_3", 0)
	apcurForPrevNewTenpoBaika_3		 = cfRequestToCCur("hidForPrevNewTenpoBaika_3", 0)
	
	apblnEnableReflectTanka				 = (cfRequestToCInt("hidEnableReflectTanka", 0) = 1)
	
End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永s
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintDefault_ErrCd = 1
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetKigyoShuseiData(ByRef rintShiyouShokuzaiSetteiKubun, ByRef rintUseSafetyFoodKubun)
'************************************************************************
'*  関数名      : Function afGetKigyoShuseiData
'*  機能概要    : 企業修正データの取得処理
'*  引数        : ByRef rintShiyouShokuzaiSetteiKubun：使用食材設定区分(OUT)
'*              : ByRef rintUseSafetyFoodKubun       ：食の安心情報サービス使用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKigyoShuseiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [使用食材設定区分]"
	xSql = xSql & ",[食の安心情報サービス使用区分]"
	xSql = xSql & " FROM [M_企業修正] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShuseiData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintShiyouShokuzaiSetteiKubun = CInt(xTempTbl(0,0))
		rintUseSafetyFoodKubun        = CInt(xTempTbl(1,0))
		
		afGetKigyoShuseiData = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKigyoShuseiData(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 1
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetHacchuKihonData(ByRef rintSpecialFormatKubun, ByRef rblnEnableShokuzaiOyaCd)
'************************************************************************
'*  関数名      : Function afGetHacchuKihonData
'*  機能概要    : 発注基本データの取得処理
'*  引数        : ByRef rintSpecialFormatKubun ：食材特殊フォーマット使用フラグ(OUT)
'*              : ByRef rblnEnableShokuzaiOyaCd：食材親CD使用フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetHacchuKihonData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材特殊フォーマット使用フラグ]"
	xSql = xSql & ",[食材親ｺｰﾄﾞ使用区分]"
	xSql = xSql & " FROM [M_発注基本] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuKihonData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintSpecialFormatKubun	 = CInt(xTempTbl(0,0))
		rblnEnableShokuzaiOyaCd	 = (CInt(xTempTbl(1,0)) = 1)
    Case SQL_DATA_NONE
		rintSpecialFormatKubun	 = 0
		rblnEnableShokuzaiOyaCd	 = False
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
	afGetHacchuKihonData = True
	
End Function

Function afValidate_EnableShokuzaiOyaCd(ByRef rblnEnableShokuzaiOyaCd)
'************************************************************************
'*  関数名      : Function afValidate_EnableShokuzaiOyaCd
'*  機能概要    : 食材親CDの妥当性チェック
'*  引数        : ByRef rblnEnableShokuzaiOyaCd：食材親CD使用フラグ(IN/OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	If rblnEnableShokuzaiOyaCd = False Then
		afValidate_EnableShokuzaiOyaCd = True
		Exit Function
	End If
	
	
	afValidate_EnableShokuzaiOyaCd = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [食材親CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidate_EnableShokuzaiOyaCd(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnEnableShokuzaiOyaCd = False
		afValidate_EnableShokuzaiOyaCd = True
    Case SQL_DATA_NONE
		afValidate_EnableShokuzaiOyaCd = True
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afIsExistHacchuControl(ByRef rblnExistHacchuControl, ByRef rintKowakeNyuryokuRiyouKubun)
'************************************************************************
'*  関数名      : Function afIsExistHacchuControl
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]存在フラグ,小分け入力利用区分の取得処理
'*  引数        : ByRef rblnExistHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ(OUT)
'*  　　        : ByRef rintKowakeNyuryokuRiyouKubun：小分け入力利用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xTempTbl
	
	afIsExistHacchuControl = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [小分け入力利用区分]"
	xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTempTbl, "afIsExistHacchuControl(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnExistHacchuControl = True
		afIsExistHacchuControl = True
        rintKowakeNyuryokuRiyouKubun	 = CInt(xTempTbl)
    Case SQL_DATA_NONE
		rblnExistHacchuControl = False
		afIsExistHacchuControl = True
        rintKowakeNyuryokuRiyouKubun	 = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing

    afIsExistHacchuControl = True
	
End Function

Function afGetRegistRule(ByRef rRegistRule)
'************************************************************************
'*  関数名      : Function afGetRegistRule
'*  機能概要    : 食材登録ルールマスタデータの取得処理
'*  引数        : ByRef rRegistRule：食材登録ルールマスタデータ格納用オブジェクト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetRegistRule = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 現設定ﾙｰﾙ.[企業食材CD桁数区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材CD桁数]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材CD頭文字区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材CD頭文字]"
	xSql = xSql & ",現設定ﾙｰﾙ.[使用コード範囲区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[使用コード範囲開始]"
	xSql = xSql & ",現設定ﾙｰﾙ.[使用コード範囲終了]"
	xSql = xSql & ",現設定ﾙｰﾙ.[自動付番区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材名称登録ルール]"
	xSql = xSql & ",現設定ﾙｰﾙ.[新規登録権限区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[更新権限区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材CD入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材名称入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業食材ｶﾅ名称入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[規格入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材大分類入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材大分類入力制御初期値区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材大分類入力制御初期値]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材中分類入力制御]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材中分類入力制御初期値区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[食材中分類入力制御初期値]"
	xSql = xSql & ",現設定ﾙｰﾙ.[企業規格委任区分]"
	xSql = xSql & ",現設定ﾙｰﾙ.[業者食材CD承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[業者食材名称承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[業者食材ｶﾅ名称承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[規格承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[規格ｶﾅ承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[配送ﾊﾟﾀｰﾝ承認通知]"
	xSql = xSql & ",現設定ﾙｰﾙ.[相場品の売価変更承認通知]"
	xSql = xSql & ",企業基本ﾙｰﾙ.[商品情報管理更新権限区分]"
	xSql = xSql & " FROM [M_食材登録ﾙｰﾙ] AS 現設定ﾙｰﾙ WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_食材登録ﾙｰﾙ] AS 企業基本ﾙｰﾙ WITH(NOLOCK)"
	xSql = xSql & " ON 企業基本ﾙｰﾙ.[企業CD] = 現設定ﾙｰﾙ.[企業CD]"
	xSql = xSql & " AND 企業基本ﾙｰﾙ.[仕入先CD] = 0"
	xSql = xSql & " WHERE 現設定ﾙｰﾙ.[企業CD] = ?"
	xSql = xSql & " AND 現設定ﾙｰﾙ.[仕入先CD] IN (0, ?)"
	xSql = xSql & " ORDER BY 現設定ﾙｰﾙ.[仕入先CD] DESC"



	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetRegistRule(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set rRegistRule = New RegistRule
		With rRegistRule
			.intKigyoShokuzaiCdKetaKubun			 = cfTryCInt(xTempTbl(0,0), 0)
			.intKigyoShokuzaiCdKetasu				 = cfTryCInt(xTempTbl(1,0), 0)
			.intKigyoShokuzaiCdPrefixKubun			 = cfTryCInt(xTempTbl(2,0), 0)
			.strKigyoShokuzaiCdPrefix				 = cfTryCStr(xTempTbl(3,0))
			.intCodeRangeKubun						 = cfTryCInt(xTempTbl(4,0), 0)
			.strCodeRangeFrom						 = cfTryCStr(xTempTbl(5,0))
			.strCodeRangeTo							 = cfTryCStr(xTempTbl(6,0))
			.intAutoNumberKubun						 = cfTryCInt(xTempTbl(7,0), 0)
			.strShokuzaiNamingRule					 = cfTryCStr(xTempTbl(8,0))
			.intRegistAuthority						 = cfTryCInt(xTempTbl(9,0), 0)
			.intUpdateAuthority						 = cfTryCInt(xTempTbl(10,0), 0)
			.intKigyoShokuzaiCdInputControl			 = cfTryCInt(xTempTbl(11,0), 0)
			.intKigyoShokuzaiNameInputControl		 = cfTryCInt(xTempTbl(12,0), 0)
			.intKigyoShokuzaiKanaNameInputControl	 = cfTryCInt(xTempTbl(13,0), 0)
			.intKikakuInputControl					 = cfTryCInt(xTempTbl(14,0), 0)
			.intDaibunruiInputControl				 = cfTryCInt(xTempTbl(15,0), 0)
			.intDaibunruiInputControlDefaultKubun	 = cfTryCInt(xTempTbl(16,0), 0)
			.intDaibunruiInputControlDefaultValue	 = cfTryCInt(xTempTbl(17,0), 0)
			.intChubunruiInputControl				 = cfTryCInt(xTempTbl(18,0), 0)
			.intChubunruiInputControlDefaultKubun	 = cfTryCInt(xTempTbl(19,0), 0)
			.intChubunruiInputControlDefaultValue	 = cfTryCInt(xTempTbl(20,0), 0)
			.intKigyoKikakuIninKubun				 = cfTryCInt(xTempTbl(21,0), 0)
			.intGyoshaShokuzaiCdShoninTsuchi		 = cfTryCInt(xTempTbl(22,0), 0)
			.intGyoshaShokuzaiNameShoninTsuchi		 = cfTryCInt(xTempTbl(23,0), 0)
			.intGyoshaShokuzaiKanaNameShoninTsuchi	 = cfTryCInt(xTempTbl(24,0), 0)
			.intKikakuShoninTsuchi					 = cfTryCInt(xTempTbl(25,0), 0)
			.intKikakuKanaShoninTsuchi				 = cfTryCInt(xTempTbl(26,0), 0)
			.intHaisouPatternShoninTsuchi			 = cfTryCInt(xTempTbl(27,0), 0)
			.intSoubahinBaikaChangeShoninTsuchi		 = cfTryCInt(xTempTbl(28,0), 0)
			.intShohinInfoKanriUpdateAuthority       = cfTryCInt(xTempTbl(29,0), 0)
		End With
		afGetRegistRule = True
    Case SQL_DATA_NONE
		Set rRegistRule = New RegistRule
		Set xParameterList = Nothing
		afGetRegistRule = True
		Exit Function
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetTorihikisetteiData(ByRef rblnUseNKaKubun)
'************************************************************************
'*  関数名      : Function afGetTorihikisetteiData
'*  機能概要    : 取引設定マスタデータの取得処理
'*  引数        : ByRef rblnUseNKaKubun：N価使用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetTorihikisetteiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [N価使用区分]"
	xSql = xSql & " FROM [M_取引設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTorihikisetteiData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnUseNKaKubun = (CInt(xTempTbl(0,0)) = 1)
		afGetTorihikisetteiData = True
    Case SQL_DATA_NONE
		rblnUseNKaKubun = False
		afGetTorihikisetteiData = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetShiiresakiMasterData(ByRef rintShiiresakiHacchuKubun)
'************************************************************************
'*  関数名      : Function afGetShiiresakiMasterData
'*  機能概要    : 仕入先マスタデータの取得処理
'*  引数        : ByRef rintShiiresakiHacchuKubun : [M_仕入先].[発注区分](OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetShiiresakiMasterData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN [M_業者企業食材].[登録日付] IS NULL THEN 5 ELSE [M_仕入先].[発注区分] END AS 仕入先発注区分"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresakiMasterData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintShiiresakiHacchuKubun = CInt(xTempTbl(0,0))
		afGetShiiresakiMasterData = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetKigyoShiiresakiData(ByRef rintForceReflectTenpoTankaKubun)
'************************************************************************
'*  関数名      : Function afGetKigyoShiiresakiData
'*  機能概要    : 企業仕入先マスタデータの取得処理
'*  引数        : ByRef rintForceReflectTenpoTankaKubun : 店舗単価強制自動反映区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKigyoShiiresakiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [店舗単価強制自動反映区分]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShiiresakiData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintForceReflectTenpoTankaKubun = CInt(xTempTbl(0,0))
		afGetKigyoShiiresakiData = True
    Case SQL_DATA_NONE
		rintForceReflectTenpoTankaKubun = 0
		afGetKigyoShiiresakiData = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afSelectExistKigyoKikakuInin(ByRef rblnEnableKikaku)
'************************************************************************
'*  関数名      : Function afSelectExistKigyoKikakuInin
'*  機能概要    : 企業規格委任マスタ存在チェックにより規格編集可否フラグを取得
'*  引数        : ByRef rblnEnableKikaku：規格編集可否フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afSelectExistKigyoKikakuInin = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT * FROM [M_企業規格委任] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afSelectExistKigyoKikakuInin(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnEnableKikaku = True
		afSelectExistKigyoKikakuInin = True
    Case SQL_DATA_NONE
		rblnEnableKikaku = False
		afSelectExistKigyoKikakuInin = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetMaxCode(ByVal vRegistRule, ByRef rstrMaxCode)
'************************************************************************
'*  関数名      : Function afGetMaxCode
'*  機能概要    : 現使用コード最大値の取得処理
'*  引数        : ByVal vRegistRule：食材登録ルールマスタデータ格納用オブジェクト(IN)
'*              : ByRef rstrMaxCode：現使用コード最大値(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetMaxCode = False
	
	Set xParameterList = New ParameterList
	'SQL文
	With vRegistRule
		xSql = "SELECT"
		xSql = xSql & " MAX(SUBSTRING([企業食材CD], ?, ?)) AS 現使用コード最大値"
		Call xParameterList.AddInteger(.KigyoShokuzaiCdPrefixLength + 1)	'頭文字桁数+1
		Call xParameterList.AddInteger(.KigyoShokuzaiCdSuffixLength)		'コード部分桁数
		xSql = xSql & " FROM [M_企業食材]"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [企業食材CD] BETWEEN ? AND ?"
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodeFrom, 13)		'企業食材CD:Varchar(13)
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodeTo, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " AND [企業食材CD] LIKE ?"
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodePattern, Len(.KigyoShokuzaiCodePattern))	'企業食材CD:Varchar(13)
	End With

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrMaxCode, "afGetMaxCode(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rstrMaxCode = CStr(cfNullToDefault(rstrMaxCode, ""))
		afGetMaxCode = True
    Case SQL_DATA_NONE
		rstrMaxCode = ""
		afGetMaxCode = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function


'******
'*----- 食材データ取得系の関数群
'******

Function afGetKigyoShokuzaiData(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetKigyoShokuzaiData
'*  機能概要    : 企業食材データの取得処理
'*  引数        : ByVal vlngShokuzaiId    ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'*              : Rev 18.7.23  【保守対応】タイムアウト対応 (loop join 追加) by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKigyoShokuzaiData = False
	
	Set xParameterList = New ParameterList
	'SQL文  
    xSql = "SELECT"
    xSql = xSql & " [VM_企業食材一覧].[企業食材CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[企業食材名称]" 
    xSql = xSql & ",[VM_企業食材一覧].[企業食材ｶﾅ名称]" 
    xSql = xSql & ",[VM_企業食材一覧].[半製品区分]"
    xSql = xSql & ",[VM_企業食材一覧].[取扱開始日]" 
    xSql = xSql & ",[VM_企業食材一覧].[取扱終了日]" 
    xSql = xSql & ",[VM_企業食材一覧].[大分類CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[中分類CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[仕入区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[経費区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[商品情報管理区分]"
    xSql = xSql & ",[VM_企業食材一覧].[棚番CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[商品区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[自社管理項目]" 
    xSql = xSql & ",[VM_企業食材一覧].[ロス管理対象区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[業者CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[規格]" 
    xSql = xSql & ",[VM_企業食材一覧].[規格ｶﾅ名称]"
    xSql = xSql & ",[VM_企業食材一覧].[調理単位CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[調理倍率]" 
    xSql = xSql & ",[VM_企業食材一覧].[廃棄率]" 
    xSql = xSql & ",[VM_企業食材一覧].[配送区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[配送部門CD]" 
    xSql = xSql & ",[VM_企業食材一覧].[本部発注単位]" 
    xSql = xSql & ",ISNULL(([本部配送ﾊﾟﾀｰﾝCD]), 0) AS [本部配送ﾊﾟﾀｰﾝCD]"   
    xSql = xSql & ",ISNULL([VM_企業食材一覧].[本部入数], 0) AS 本部入数" 
    xSql = xSql & ",[VM_企業食材一覧].[本部在庫単位]"
    xSql = xSql & ",[VM_企業食材一覧].[新振替単価開始日]" 
    xSql = xSql & ",[VM_企業食材一覧].[振替単価]" 
    xSql = xSql & ",[VM_企業食材一覧].[振替単価適用区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[新振替単価]" 
    xSql = xSql & ",[VM_企業食材一覧].[新振替単価適用区分]"
    xSql = xSql & ",[VM_企業食材一覧].[使用区分]" 
    xSql = xSql & ",[VM_企業食材一覧].[現使用区分]" 
    xSql = xSql & ",ISNULL(NULLIF([修正日付], ''), ISNULL([登録日付], '')) AS 修正日付"
    xSql = xSql & ",ISNULL([企業反映日付], '') AS 企業反映日付"
    xSql = xSql & ",CASE WHEN [VM_企業食材一覧].[配送部門CD] = 9999 THEN 9999 ELSE ISNULL(WK_配送部門.表示順, 0) END AS 配送部門IDX"
    xSql = xSql & ",[M_企業食材].[食材親CD]"
    xSql = xSql & ",ISNULL(([小分け対象ﾌﾗｸﾞ]), 0) AS [小分け対象ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [VM_企業食材一覧]" 
    xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK) ON [M_企業食材].[企業CD] = [VM_企業食材一覧].[企業CD]" 
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [VM_企業食材一覧].[企業食材CD]"
    xSql = xSql & " LEFT LOOP JOIN" 
    xSql = xSql & " ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
    xSql = xSql & ") AS WK_配送部門"
    xSql = xSql & " ON WK_配送部門.企業CD = [VM_企業食材一覧].[企業CD]" 
    xSql = xSql & " AND WK_配送部門.店舗CD = [VM_企業食材一覧].[配送部門CD]" 
    xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShokuzaiData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrKigyoShokuzaiCd				 =  cfTryCStr(xTempTbl(0,0))
		apstrKigyoShokuzaiName				 =  cfTryCStr(xTempTbl(1,0))
		apstrKigyoShokuzaiKanaName			 =  cfTryCStr(xTempTbl(2,0))
		apintHanseihinKubun					 =  cfTryCInt(xTempTbl(3,0), Null)
		apstrUsableDateFrom					 = afTryCDate(xTempTbl(4,0))
		apstrUsableDateTo					 = afTryCDate(xTempTbl(5,0))
		apintDaiBunruiCd					 =  cfTryCInt(xTempTbl(6,0), Null)
		apintChuBunruiCd					 =  cfTryCInt(xTempTbl(7,0), 0)
		apintShiireKubun					 =  cfTryCInt(xTempTbl(8,0), 0)
		apintKeihiKubun						 =  cfTryCInt(xTempTbl(9,0), 0)
		apintShohinInfoKanriKubun		     =  cfTryCInt(xTempTbl(10,0), 0)
		apintTanabanCd						 =  cfTryCInt(xTempTbl(11,0), 0)
		apintShohinKubun					 =  cfTryCInt(xTempTbl(12,0), 0)
		apstrJishaKanriKoumoku				 =  cfTryCStr(xTempTbl(13,0))
		apintLossKanriTaishoKubun			 =  cfTryCInt(xTempTbl(14,0), 1)
		aplngShiiresakiCd					 =  cfTryCLng(xTempTbl(15,0), 0)
		apstrKikakuName						 =  cfTryCStr(xTempTbl(16,0))
		apstrKikakuKanaName					 =  cfTryCStr(xTempTbl(17,0))
		apintChouriTani						 =  cfTryCInt(xTempTbl(18,0), 0)
		apcurChouriRate						 =  cfTryCCur(xTempTbl(19,0), 1)
		apcurHaikiRate						 =  cfTryCCur(xTempTbl(20,0), 0)
		apintHaisouKubun					 =  cfTryCInt(xTempTbl(21,0), 0)
		apintHaisouBumonCd					 =  cfTryCInt(xTempTbl(22,0), 0)
		apintHonbuHacchuTani				 =  cfTryCInt(xTempTbl(23,0), 0)
		apintHonbuHaisouPatternCd			 =  cfTryCInt(xTempTbl(24,0), 0)
		apcurHonbuHacchuIrisu				 =  cfTryCCur(xTempTbl(25,0), 1)
		apintHonbuZaikoTani					 =  cfTryCInt(xTempTbl(26,0), 0)
		apstrNewFurikaeTankaBeginDate		 = afTryCDate(xTempTbl(27,0))
		apcurOldFurikaeTanka				 =  cfTryCCur(xTempTbl(28,0), 0)
		apintOldFurikaeTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(29,0), 0)
		apcurNewFurikaeTanka				 =  cfTryCCur(xTempTbl(30,0), 0)
		apintNewFurikaeTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(31,0), 0)
		apintUseKubun						 =  cfTryCInt(xTempTbl(32,0), 0)
		apintCurrentUseKubun				 =  cfTryCInt(xTempTbl(33,0), 0)
		apstrUpdateDate						 =  cfTryCStr(xTempTbl(34,0))
		apstrKigyoHaneiDate					 =  cfTryCStr(xTempTbl(35,0))
		apintHaisouBumonIdx					 =  cfTryCInt(xTempTbl(36,0), 0)
		apstrShokuzaiOyaCd					 =  cfTryCStr(xTempTbl(37,0))
        apintKowakeTaishoKubun			     =  cfTryCInt(xTempTbl(38,0), 0)
        
        
		
		apstrCurrent_KigyoShokuzaiName		 = apstrKigyoShokuzaiName
		apstrCurrent_KigyoShokuzaiKanaName	 = apstrKigyoShokuzaiKanaName
		apstrCurrent_UsableDateFrom			 = apstrUsableDateFrom
		apstrCurrent_UsableDateTo			 = apstrUsableDateTo
		apintCurrent_DaiBunruiCd			 = apintDaiBunruiCd
		apintCurrent_ChuBunruiCd			 = apintChuBunruiCd
		
		afGetKigyoShokuzaiData = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogDebug_Param("afGetKigyoShokuzaiData(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
		apintDefault_ErrCd = 15
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetKigyoShokuzaiHanseihinData(ByVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : Function afGetKigyoShokuzaiHanseihinData
'*  機能概要    : 企業食材データ(半製品)の取得処理
'*  引数        : ByVal vstrKigyoShokuzaiCd ：企業食材CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKigyoShokuzaiHanseihinData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[企業食材ｶﾅ名称]"
	xSql = xSql & ",[半製品区分]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[仕入区分]"
	xSql = xSql & ",[経費区分]"
	xSql = xSql & ",[棚番CD]"
	xSql = xSql & ",[商品区分]"
	xSql = xSql & ",[自社管理項目]"
	xSql = xSql & ",[ロス管理対象区分]"
	xSql = xSql & ",[新半製品開始日]"
	xSql = xSql & ",[半製品原価]"
	xSql = xSql & ",[新半製品原価]"
	xSql = xSql & ",[調理単位CD]"
	xSql = xSql & ",[調理倍率]"
	xSql = xSql & ",[廃棄率]"
	xSql = xSql & ",[配送区分]"
	xSql = xSql & ",[配送部門CD]"
	xSql = xSql & ",[本部発注単位]"
	xSql = xSql & ",[本部配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",ISNULL([本部入数], 0) AS 本部入数"
	xSql = xSql & ",[本部在庫単位]"
	xSql = xSql & ",[新振替単価開始日]"
	xSql = xSql & ",[振替単価]"
	xSql = xSql & ",[振替単価適用区分]"
	xSql = xSql & ",[新振替単価]"
	xSql = xSql & ",[新振替単価適用区分]"
	xSql = xSql & ",CASE WHEN [M_企業食材].[配送部門CD] = 9999 THEN 9999 ELSE ISNULL(WK_配送部門.表示順, 0) END AS 配送部門IDX"
	xSql = xSql & ",[半製品取扱開始日]"
	xSql = xSql & ",[半製品取扱終了日]"
    xSql = xSql & ",[小分け対象ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_配送部門"
	xSql = xSql & " ON WK_配送部門.企業CD = [M_企業食材].[企業CD]"
	xSql = xSql & " AND WK_配送部門.店舗CD = [M_企業食材].[配送部門CD]"
	xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(vstrKigyoShokuzaiCd, 13)			'企業食材CD:Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShokuzaiHanseihinData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrKigyoShokuzaiCd				 =  cfTryCStr(xTempTbl(0,0))
		apstrKigyoShokuzaiName				 =  cfTryCStr(xTempTbl(1,0))
		apstrKigyoShokuzaiKanaName			 =  cfTryCStr(xTempTbl(2,0))
		apintHanseihinKubun					 =  cfTryCInt(xTempTbl(3,0), 0)
		apintDaiBunruiCd					 =  cfTryCInt(xTempTbl(4,0), 0)
		apintChuBunruiCd					 =  cfTryCInt(xTempTbl(5,0), 0)
		apintShiireKubun					 =  cfTryCInt(xTempTbl(6,0), 0)
		apintKeihiKubun						 =  cfTryCInt(xTempTbl(7,0), 0)
		apintTanabanCd						 =  cfTryCInt(xTempTbl(8,0), 0)
		apintShohinKubun					 =  cfTryCInt(xTempTbl(9,0), 0)
		apstrJishaKanriKoumoku				 =  cfTryCStr(xTempTbl(10,0))
		apintLossKanriTaishoKubun			 =  cfTryCInt(xTempTbl(11,0), 0)
		apstrNewHanseihinBeginDate			 = afTryCDate(xTempTbl(12,0))
		apcurOldHanseihinGenka				 =  cfTryCCur(xTempTbl(13,0), 0)
		apcurNewHanseihinGenka				 =  cfTryCCur(xTempTbl(14,0), 0)
		apintChouriTani						 =  cfTryCInt(xTempTbl(15,0), 0)
		apcurChouriRate						 =  cfTryCCur(xTempTbl(16,0), 1)
		apcurHaikiRate						 =  cfTryCCur(xTempTbl(17,0), 0)
		apintHaisouKubun					 =  cfTryCInt(xTempTbl(18,0), 0)
		apintHaisouBumonCd					 =  cfTryCInt(xTempTbl(19,0), 0)
		apintHonbuHacchuTani				 =  cfTryCInt(xTempTbl(20,0), 0)
		apintHonbuHaisouPatternCd			 =  cfTryCInt(xTempTbl(21,0), 0)
		apcurHonbuHacchuIrisu				 =  cfTryCCur(xTempTbl(22,0), 1)
		apintHonbuZaikoTani					 =  cfTryCInt(xTempTbl(23,0), 0)
		apstrNewFurikaeTankaBeginDate		 = afTryCDate(xTempTbl(24,0))
		apcurOldFurikaeTanka				 =  cfTryCCur(xTempTbl(25,0), 0)
		apintOldFurikaeTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(26,0), 0)
		apcurNewFurikaeTanka				 =  cfTryCCur(xTempTbl(27,0), 0)
		apintNewFurikaeTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(28,0), 0)
		apintHaisouBumonIdx					 =  cfTryCInt(xTempTbl(29,0), 0)
		apstrHanseihinUsableBeginDateFrom	 = afTryCDate(xTempTbl(30,0))
		apstrHanseihinUsableBeginDateTo		 = afTryCDate(xTempTbl(31,0))
        apintKowakeTaishoKubun			     =  cfTryCInt(xTempTbl(32,0), 0)
		
		apstrCurrent_KigyoShokuzaiName		 = apstrKigyoShokuzaiName
		apstrCurrent_KigyoShokuzaiKanaName	 = apstrKigyoShokuzaiKanaName
		apintCurrent_DaiBunruiCd			 = apintDaiBunruiCd
		apintCurrent_ChuBunruiCd			 = apintChuBunruiCd
		
		afGetKigyoShokuzaiHanseihinData = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogDebug_Param("afGetKigyoShokuzaiHanseihinData(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
		apintDefault_ErrCd = 12
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetShoninStatus(ByVal vlngShokuzaiId, ByRef rintShoninStatus)
'************************************************************************
'*  関数名      : Function afGetShoninStatus
'*  機能概要    : 業者企業食材の承認ステータス取得処理
'*  引数        : ByVal vlngShokuzaiId    ：食材ID(IN)
'*              : ByRef rintShoninStatus  ：承認ステータス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetShoninStatus = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT TOP 1 [ステータス]"
	xSql = xSql & " FROM [M_業者企業食材_承認履歴]"
	xSql = xSql & " WHERE [食材ID] = ?"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_業者企業食材_承認履歴] AS TMP"
	xSql = xSql & " WHERE TMP.[食材ID] = [M_業者企業食材_承認履歴].[食材ID]"
	xSql = xSql & "   AND TMP.[更新日時] > [M_業者企業食材_承認履歴].[更新日時]"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShoninStatus(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintShoninStatus =  cfTryCInt(xTempTbl(0,0), P_CON_SHONIN_STATUS_APPLY_NEW)
		afGetShoninStatus = True
    Case SQL_DATA_NONE
		rintShoninStatus = P_CON_SHONIN_STATUS_APPLY_NEW
		afGetShoninStatus = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetGyoshaShokuzaiData(ByVal vlngShokuzaiId, ByVal vintDataMode)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData
'*  機能概要    : 業者食材データの取得処理
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*              : ByVal vintDataMode       ：データモード(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Dim xstrCurrentDate
	xstrCurrentDate = Left(cfSetDatetime(), 10)
	
	afGetGyoshaShokuzaiData = False
	
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		'承認画面の場合
		Select Case vintDataMode
		Case DATA_INS_INS
			'業者の登録食材
			If Not(afGetGyoshaShokuzaiData_Insert(vlngShokuzaiId, vintDataMode)) Then
				Exit Function
			End If
		Case DATA_INS_UPD, DATA_UPD_OLD
			'業者の食材更新情報
			If Not(afGetGyoshaShokuzaiData_Update_Shonin(vlngShokuzaiId, vintDataMode)) Then
				Exit Function
			End If
		End Select
		apcurForPrevOldHonbuBaika		= apcurCurrent_OldHonbuBaika
		apcurForPrevOldTenpoBaika		= afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
		apstrForPrevNewTankaBeginDate	= apstrCurrent_NewTankaBeginDate
		apcurForPrevNewHonbuBaika		= apcurCurrent_NewHonbuBaika
		apcurForPrevNewTenpoBaika		= afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
		apcurForPrevOldHonbuBaika_2		= apcurCurrent_OldHonbuBaika_2
		apcurForPrevOldTenpoBaika_2		= afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		apcurForPrevNewHonbuBaika_2		= apcurCurrent_NewHonbuBaika_2
		apcurForPrevNewTenpoBaika_2		= afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
		apcurForPrevOldHonbuBaika_3		= apcurCurrent_OldHonbuBaika_3
		apcurForPrevOldTenpoBaika_3		= afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
		apcurForPrevNewHonbuBaika_3		= apcurCurrent_NewHonbuBaika_3
		apcurForPrevNewTenpoBaika_3		= afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		'企業食材画面(食材)の場合
		Select Case vintDataMode
		Case DATA_INS_INS_ICHIRAN	'（他のユーザがM_企業食材を削除した場合）
			If Not(afGetGyoshaShokuzaiData_Insert(vlngShokuzaiId, vintDataMode)) Then
				Exit Function
			End If
		Case DATA_INS_UPD_ICHIRAN, DATA_UPD_TT_ICHIRAN, DATA_UPD_OLD_ICHIRAN
			If Not(afGetGyoshaShokuzaiData_Update_Ichiran(vlngShokuzaiId, vintDataMode)) Then
				Exit Function
			End If
		End Select
		apcurForPrevOldHonbuBaika		= apcurOldHonbuBaika
		apcurForPrevOldTenpoBaika		= afCulculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
		apstrForPrevNewTankaBeginDate	= apstrNewTankaBeginDate
		apcurForPrevNewHonbuBaika		= apcurNewHonbuBaika
		apcurForPrevNewTenpoBaika		= afCulculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
		apcurForPrevOldHonbuBaika_2		= apcurOldHonbuBaika_2
		apcurForPrevOldTenpoBaika_2		= afCulculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		apcurForPrevNewHonbuBaika_2		= apcurNewHonbuBaika_2
		apcurForPrevNewTenpoBaika_2		= afCulculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		apcurForPrevOldHonbuBaika_3		= apcurOldHonbuBaika_3
		apcurForPrevOldTenpoBaika_3		= afCulculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
		apcurForPrevNewHonbuBaika_3		= apcurNewHonbuBaika_3
		apcurForPrevNewTenpoBaika_3		= afCulculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
	Case Else
		apintDefault_ErrCd = 9999
		Exit Function
	End Select
	If apstrNewTankaBeginDate = P_CON_DATE_ALL_9 Then
		apstrOld_NewTankaBeginDate = ""
	Else
		apstrOld_NewTankaBeginDate = apstrNewTankaBeginDate
	End If
	apblnReflectTanka = False
	apblnReflectTanka_2 = False
	apblnReflectTanka_3 = False
	
	If apstrNewTankaBeginDate <= xstrCurrentDate Then
		apblnEnableReflectTanka = True
	End If
	
	afGetGyoshaShokuzaiData = True
	
End Function

Function afGetGyoshaShokuzaiData_Insert(ByVal vlngShokuzaiId, ByVal vintDataMode)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData_Insert
'*  機能概要    : 業者食材データの取得処理(Insert)
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*              : ByVal vintDataMode       ：データモード(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetGyoshaShokuzaiData_Insert = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_業者企業食材].[企業食材名称] AS 企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[企業食材ｶﾅ名称] AS 企業食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[業者取扱開始日] AS 業者取扱開始日"
	xSql = xSql & ",[M_業者企業食材].[業者取扱終了日] AS 業者取扱終了日"
	xSql = xSql & ",[M_業者企業食材].[大分類CD] AS 大分類コード"
	xSql = xSql & ",[M_業者企業食材].[中分類CD] AS 中分類コード"
	xSql = xSql & ",VM_企業仕入先.仕入先CD AS 仕入先CD"
	xSql = xSql & ",VM_企業仕入先.仕入先略称 AS 仕入先名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材CD] AS 業者食材CD"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] AS 業者企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材ｶﾅ名称] AS 業者食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",[M_業者企業食材].[業者単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[業者消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[業者物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[業者相場品区分] AS 相場品区分"
	xSql = xSql & ",CASE WHEN [M_業者企業食材].[登録日付] IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END AS 仕入先発注区分"
	xSql = xSql & ",VM_企業仕入先.業者委任ﾌﾗｸﾞ"
	xSql = xSql & ",[M_業者企業食材].[業者本部旧売価] AS 本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧売価] AS 店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧単価適用区分] AS 店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者新単価開始日] AS 新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者本部新売価] AS 本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新売価] AS 店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新単価適用区分] AS 店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注単位] AS 発注単位"
	xSql = xSql & ",[M_業者企業食材].[業者発注入数] AS 発注入数"
	xSql = xSql & ",[M_業者企業食材].[業者備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部旧売価] AS 前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗旧売価] AS 前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回新単価開始日] AS 前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部新売価] AS 前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗新売価] AS 前回店舗新売価"
	xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN VM_企業仕入先"
	xSql = xSql & " ON VM_企業仕入先.[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " AND VM_企業仕入先.[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Insert(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrKigyoShokuzaiName		 =  cfTryCStr(xTempTbl(0,0))
		apstrKigyoShokuzaiKanaName	 =  cfTryCStr(xTempTbl(1,0))
		If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then
			apstrUsableDateFrom			 = afTryCDate(xTempTbl(2,0))
			apstrUsableDateTo			 = afTryCDate(xTempTbl(3,0))
		Else
			'他のユーザがM_企業食材を削除した場合
			apstrCurrent_UsableDateFrom	 = afTryCDate(xTempTbl(2,0))
			apstrCurrent_UsableDateTo	 = afTryCDate(xTempTbl(3,0))
		End If
		apintDaiBunruiCd				 =  cfTryCInt(xTempTbl(4,0), 0)
		apintChuBunruiCd				 =  cfTryCInt(xTempTbl(5,0), 0)
		aplngShiiresakiCd				 =  cfTryCLng(xTempTbl(6,0), 0)
		apstrShiiresakiName				 =  cfTryCStr(xTempTbl(7,0))
		apstrGyoshaShokuzaiCd			 =  cfTryCStr(xTempTbl(8,0))
		apstrGyoshaShokuzaiName			 =  cfTryCStr(xTempTbl(9,0))
		apstrGyoshaShokuzaiKanaName		 =  cfTryCStr(xTempTbl(10,0))
		apintHaisouPatternCd			 =  cfTryCInt(xTempTbl(11,0), 0)
		apintTankaTani					 =  cfTryCInt(xTempTbl(12,0), 0)
		apintDecimalHacchu				 =  cfTryCInt(xTempTbl(13,0), P_CON_DECIMAL_HACCHU_TRUE)
		apintTaxKubun					 =  cfTryCInt(xTempTbl(14,0), P_CON_TAX_KUBUN_SOTOZEI)
		apintHacchuKubun				 =  cfTryCInt(xTempTbl(15,0), P_CON_HACCHU_KUBUN_NORMAL)
		apintButsuryuKubun				 =  cfTryCInt(xTempTbl(16,0), P_CON_BUTSURYU_CHOKUSOU)
		apintShokuchiKubun				 =  cfTryCInt(xTempTbl(17,0), P_CON_SHOKUCHI_KUBUN_IPPAN)
		apintSoubahinKubun				 =  cfTryCInt(xTempTbl(18,0), P_CON_SOUBAHIN_KUBUN_NORMAL)
		apintShiiresakiHacchuKubun		 =  cfTryCInt(xTempTbl(19,0), P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT)
		apintGyoshaIninFlg				 =  cfTryCInt(xTempTbl(20,0), 0)
		apcurOldHonbuBaika				 =  cfTryCCur(xTempTbl(21,0), 0)
		apcurOldTenpoBaika				 =  cfTryCCur(xTempTbl(22,0), 0)
		apintOldTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(23,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apstrNewTankaBeginDate			 = afTryCDate(xTempTbl(24,0))
		apcurNewHonbuBaika				 =  cfTryCCur(xTempTbl(25,0), 0)
		apcurNewTenpoBaika				 =  cfTryCCur(xTempTbl(26,0), 0)
		apintNewTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(27,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apintHacchuTani					 =  cfTryCInt(xTempTbl(28,0), 0)
		apcurHacchuIrisu				 =  cfTryCCur(xTempTbl(29,0), 1)
		apstrShokuzaiBikou				 =  cfTryCStr(xTempTbl(30,0))
		apcurPrevOldHonbuBaika			 =  cfTryCStr(xTempTbl(31,0))
		apcurPrevOldTenpoBaika			 =  cfTryCStr(xTempTbl(32,0))
		apstrPrevNewTankaBeginDate		 = afTryCDate(xTempTbl(33,0))
		apcurPrevNewHonbuBaika			 =  cfTryCStr(xTempTbl(34,0))
		apcurPrevNewTenpoBaika			 =  cfTryCStr(xTempTbl(35,0))
		
		apintCurrent_DaiBunruiCd		 = apintDaiBunruiCd
		apintCurrent_ChuBunruiCd		 = apintChuBunruiCd
		apintCurrent_TankaTani			 = apintTankaTani
		apintCurrent_DecimalHacchu		 = apintDecimalHacchu
		apintCurrent_TaxKubun			 = apintTaxKubun
		apintCurrent_HacchuKubun		 = apintHacchuKubun
		apintCurrent_ButsuryuKubun		 = apintButsuryuKubun
		apintCurrent_ShokuchiKubun		 = apintShokuchiKubun
		apintCurrent_SoubahinKubun		 = apintSoubahinKubun
		apcurCurrent_OldHonbuBaika				 = apcurOldHonbuBaika
		apcurCurrent_OldTenpoBaika				 = apcurOldTenpoBaika
		apintCurrent_OldTenpoTankaTekiyouKubun	 = apintOldTenpoTankaTekiyouKubun
		apstrCurrent_NewTankaBeginDate			 = apstrNewTankaBeginDate
		apcurCurrent_NewHonbuBaika				 = apcurNewHonbuBaika
		apcurCurrent_NewTenpoBaika				 = apcurNewTenpoBaika
		apcurCurrent_NewTenpoBaikaResult		 = apcurNewTenpoBaikaResult
		apintCurrent_NewTenpoTankaTekiyouKubun	 = apintNewTenpoTankaTekiyouKubun
		apintCurrent_HacchuTani					 = apintHacchuTani
		apcurCurrent_HacchuIrisu				 = apcurHacchuIrisu
		apstrCurrent_ShokuzaiBikou				 = apstrShokuzaiBikou
		apcurCurrent_PrevOldHonbuBaika			 = apcurPrevOldHonbuBaika
		apcurCurrent_PrevOldTenpoBaika			 = apcurPrevOldTenpoBaika
		apstrCurrent_PrevNewTankaBeginDate		 = apstrPrevNewTankaBeginDate
		apcurCurrent_PrevNewHonbuBaika			 = apcurPrevNewHonbuBaika
		apcurCurrent_PrevNewTenpoBaika			 = apcurPrevNewTenpoBaika
		
		If apblnUseNKaKubun Then
			xParameterList.Clear
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " [M_業者企業食材_単価].[業者本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注単位]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注入数]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者備考]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗新売価]"
			xSql = xSql & " FROM [M_業者企業食材_単価]"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(2, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Insert(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_2 = True
				apcurOldHonbuBaika_2					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_2					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_2					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_2					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_2						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_2						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_2					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_2				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_2				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_2				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_2				 = cfTryCCur(xTempTbl(14,0), 0)
            Case SQL_DATA_NONE
				apblnEnableTanka_2 = False
				apcurOldHonbuBaika_2					 = 0
				apcurOldTenpoBaika_2					 = 0
				apintOldTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_2					 = 0
				apcurNewTenpoBaika_2					 = 0
				apintNewTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_2						 = 0
				apcurHacchuIrisu_2						 = 1
				apstrShokuzaiBikou_2					 = ""
				apcurPrevOldHonbuBaika_2				 = 0
				apcurPrevOldTenpoBaika_2				 = 0
				apcurPrevNewHonbuBaika_2				 = 0
				apcurPrevNewTenpoBaika_2				 = 0
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select

			apcurCurrent_OldHonbuBaika_2			 = apcurOldHonbuBaika_2
			apcurCurrent_OldTenpoBaika_2			 = apcurOldTenpoBaika_2
			apintCurrent_OldTenpoTankaTekiyouKubun_2 = apintOldTenpoTankaTekiyouKubun_2
			apcurCurrent_NewHonbuBaika_2			 = apcurNewHonbuBaika_2
			apcurCurrent_NewTenpoBaika_2			 = apcurNewTenpoBaika_2
			apcurCurrent_NewTenpoBaikaResult_2		 = apcurNewTenpoBaikaResult_2
			apintCurrent_NewTenpoTankaTekiyouKubun_2 = apintNewTenpoTankaTekiyouKubun_2
			apintCurrent_HacchuTani_2				 = apintHacchuTani_2
			apcurCurrent_HacchuIrisu_2				 = apcurHacchuIrisu_2
			apstrCurrent_ShokuzaiBikou_2			 = apstrShokuzaiBikou_2
			apcurCurrent_PrevOldHonbuBaika_2		 = apcurPrevOldHonbuBaika_2
			apcurCurrent_PrevOldTenpoBaika_2		 = apcurPrevOldTenpoBaika_2
			apcurCurrent_PrevNewHonbuBaika_2		 = apcurPrevNewHonbuBaika_2
			apcurCurrent_PrevNewTenpoBaika_2		 = apcurPrevNewTenpoBaika_2
			
			xParameterList.Clear
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(3, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Insert(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_3 = True
				apcurOldHonbuBaika_3					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_3					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_3					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_3					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_3						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_3						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_3					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_3				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_3				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_3				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_3				 = cfTryCCur(xTempTbl(14,0), 0)
            Case SQL_DATA_NONE
				apblnEnableTanka_3 = False
				apcurOldHonbuBaika_3					 = 0
				apcurOldTenpoBaika_3					 = 0
				apintOldTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_3					 = 0
				apcurNewTenpoBaika_3					 = 0
				apintNewTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_3						 = 0
				apcurHacchuIrisu_3						 = 1
				apstrShokuzaiBikou_3					 = ""
				apcurPrevOldHonbuBaika_3				 = 0
				apcurPrevOldTenpoBaika_3				 = 0
				apcurPrevNewHonbuBaika_3				 = 0
				apcurPrevNewTenpoBaika_3				 = 0
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select
			
			apcurCurrent_OldHonbuBaika_3			 = apcurOldHonbuBaika_3
			apcurCurrent_OldTenpoBaika_3			 = apcurOldTenpoBaika_3
			apintCurrent_OldTenpoTankaTekiyouKubun_3 = apintOldTenpoTankaTekiyouKubun_3
			apcurCurrent_NewHonbuBaika_3			 = apcurNewHonbuBaika_3
			apcurCurrent_NewTenpoBaika_3			 = apcurNewTenpoBaika_3
			apcurCurrent_NewTenpoBaikaResult_3		 = apcurNewTenpoBaikaResult_3
			apintCurrent_NewTenpoTankaTekiyouKubun_3 = apintNewTenpoTankaTekiyouKubun_3
			apintCurrent_HacchuTani_3				 = apintHacchuTani_3
			apcurCurrent_HacchuIrisu_3				 = apcurHacchuIrisu_3
			apstrCurrent_ShokuzaiBikou_3			 = apstrShokuzaiBikou_3
			apcurCurrent_PrevOldHonbuBaika_3		 = apcurPrevOldHonbuBaika_3
			apcurCurrent_PrevOldTenpoBaika_3		 = apcurPrevOldTenpoBaika_3
			apcurCurrent_PrevNewHonbuBaika_3		 = apcurPrevNewHonbuBaika_3
			apcurCurrent_PrevNewTenpoBaika_3		 = apcurPrevNewTenpoBaika_3
		End If
		
		afGetGyoshaShokuzaiData_Insert = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 7
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetGyoshaShokuzaiData_Update_Shonin(ByVal vlngShokuzaiId, ByVal vintDataMode)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData_Update_Shonin
'*  機能概要    : 業者食材データの取得処理(Update・承認用)
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*              : ByVal vintDataMode       ：データモード(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetGyoshaShokuzaiData_Update_Shonin = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN VM_企業仕入先.業者委任ﾌﾗｸﾞ=1 THEN [M_業者企業食材].[企業食材名称] ELSE [M_企業食材].[企業食材名称] END AS 企業食材名称"
	xSql = xSql & ",CASE WHEN VM_企業仕入先.業者委任ﾌﾗｸﾞ=1 THEN [M_業者企業食材].[企業食材ｶﾅ名称] ELSE [M_企業食材].[企業食材ｶﾅ名称] END AS 企業食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[業者取扱開始日] AS 業者取扱開始日"
	xSql = xSql & ",[M_業者企業食材].[業者取扱終了日] AS 業者取扱終了日"
	xSql = xSql & ",CASE WHEN VM_企業仕入先.業者委任ﾌﾗｸﾞ=1 THEN [M_業者企業食材].[大分類CD] ELSE [M_企業食材].[大分類CD] END AS 大分類コード"
	xSql = xSql & ",CASE WHEN VM_企業仕入先.業者委任ﾌﾗｸﾞ=1 THEN [M_業者企業食材].[中分類CD] ELSE [M_企業食材].[中分類CD] END AS 中分類コード"
	xSql = xSql & ",VM_企業仕入先.仕入先CD AS 仕入先CD"
	xSql = xSql & ",VM_企業仕入先.仕入先略称 AS 仕入先名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材CD] AS 業者食材CD"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] AS 業者企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材ｶﾅ名称] AS 業者食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",[M_業者企業食材].[業者単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[業者小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[業者消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[業者物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[業者相場品区分] AS 相場品区分"
	xSql = xSql & ",CASE WHEN [M_業者企業食材].[登録日付] IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END AS 仕入先発注区分"
	xSql = xSql & ",VM_企業仕入先.業者委任ﾌﾗｸﾞ"
	xSql = xSql & ",[M_業者企業食材].[業者本部旧売価] AS 本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧売価] AS 店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧単価適用区分] AS 店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者新単価開始日] AS 新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者本部新売価] AS 本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新売価] AS 店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新単価適用区分] AS 店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注単位] AS 発注単位"
	xSql = xSql & ",[M_業者企業食材].[業者発注入数] AS 発注入数"
	xSql = xSql & ",[M_業者企業食材].[業者備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部旧売価] AS 前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗旧売価] AS 前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回新単価開始日] AS 前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部新売価] AS 前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗新売価] AS 前回店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[相場品区分] AS 相場品区分"
	xSql = xSql & ",[M_業者企業食材].[本部旧売価] AS 本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[店舗旧売価] AS 店舗旧売価"
	If apintDataMode = DATA_UPD_OLD Then
		xSql = xSql & ",[M_業者企業食材].[店舗旧単価適用区分] AS 店舗旧単価適用区分"
	Else
		xSql = xSql & ",[M_業者企業食材].[業者店舗旧単価適用区分] AS 店舗旧単価適用区分"
	End If
	xSql = xSql & ",[M_業者企業食材].[新単価開始日] AS 新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[本部新売価] AS 本部新売価"
	xSql = xSql & ",[M_業者企業食材].[店舗新売価] AS 店舗新売価"
	If apintDataMode = DATA_UPD_OLD Then
		xSql = xSql & ",[M_業者企業食材].[店舗新単価適用区分] AS 店舗新単価適用区分"
	Else
		xSql = xSql & ",[M_業者企業食材].[業者店舗新単価適用区分] AS 店舗新単価適用区分"
	End If
	xSql = xSql & ",[M_業者企業食材].[発注単位] AS 発注単位"
	xSql = xSql & ",[M_業者企業食材].[発注入数] AS 発注入数"
	xSql = xSql & ",[M_業者企業食材].[備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[前回本部旧売価] AS 前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗旧売価] AS 前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回新単価開始日] AS 前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[前回本部新売価] AS 前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗新売価] AS 前回店舗新売価"
	xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業食材].[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " AND [M_企業食材].[企業食材CD] = [M_業者企業食材].[企業食材CD]"
	xSql = xSql & " INNER JOIN VM_企業仕入先"
	xSql = xSql & " ON VM_企業仕入先.[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " AND VM_企業仕入先.[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Shonin(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrKigyoShokuzaiName			 =  cfTryCStr(xTempTbl(0,0))
		apstrKigyoShokuzaiKanaName		 =  cfTryCStr(xTempTbl(1,0))
		apstrUsableDateFrom				 = afTryCDate(xTempTbl(2,0))
		apstrUsableDateTo				 = afTryCDate(xTempTbl(3,0))
		apintDaiBunruiCd				 =  cfTryCInt(xTempTbl(4,0), 0)
		apintChuBunruiCd				 =  cfTryCInt(xTempTbl(5,0), 0)
		aplngShiiresakiCd				 =  cfTryCLng(xTempTbl(6,0), 0)
		apstrShiiresakiName				 =  cfTryCStr(xTempTbl(7,0))
		apstrGyoshaShokuzaiCd			 =  cfTryCStr(xTempTbl(8,0))
		apstrGyoshaShokuzaiName			 =  cfTryCStr(xTempTbl(9,0))
		apstrGyoshaShokuzaiKanaName		 =  cfTryCStr(xTempTbl(10,0))
		apintHaisouPatternCd			 =  cfTryCInt(xTempTbl(11,0), 0)
		apintTankaTani					 =  cfTryCInt(xTempTbl(12,0), 0)
		apintDecimalHacchu				 =  cfTryCInt(xTempTbl(13,0), P_CON_DECIMAL_HACCHU_TRUE)
		apintTaxKubun					 =  cfTryCInt(xTempTbl(14,0), P_CON_TAX_KUBUN_SOTOZEI)
		apintHacchuKubun				 =  cfTryCInt(xTempTbl(15,0), P_CON_HACCHU_KUBUN_NORMAL)
		apintButsuryuKubun				 =  cfTryCInt(xTempTbl(16,0), P_CON_BUTSURYU_CHOKUSOU)
		apintShokuchiKubun				 =  cfTryCInt(xTempTbl(17,0), P_CON_SHOKUCHI_KUBUN_IPPAN)
		apintSoubahinKubun				 =  cfTryCInt(xTempTbl(18,0), P_CON_SOUBAHIN_KUBUN_NORMAL)
		apintShiiresakiHacchuKubun		 =  cfTryCInt(xTempTbl(19,0), P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT)
		apintGyoshaIninFlg				 =  cfTryCInt(xTempTbl(20,0), 0)
		apcurOldHonbuBaika				 =  cfTryCCur(xTempTbl(21,0), 0)
		apcurOldTenpoBaika				 =  cfTryCCur(xTempTbl(22,0), 0)
		apintOldTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(23,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apstrNewTankaBeginDate			 = afTryCDate(xTempTbl(24,0))
		apcurNewHonbuBaika				 =  cfTryCCur(xTempTbl(25,0), 0)
		apcurNewTenpoBaika				 =  cfTryCCur(xTempTbl(26,0), 0)
		apintNewTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(27,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apintHacchuTani					 =  cfTryCInt(xTempTbl(28,0), 0)
		apcurHacchuIrisu				 =  cfTryCCur(xTempTbl(29,0), 1)
		apstrShokuzaiBikou				 =  cfTryCStr(xTempTbl(30,0))
		apcurPrevOldHonbuBaika			 =  cfTryCStr(xTempTbl(31,0))
		apcurPrevOldTenpoBaika			 =  cfTryCStr(xTempTbl(32,0))
		apstrPrevNewTankaBeginDate		 = afTryCDate(xTempTbl(33,0))
		apcurPrevNewHonbuBaika			 =  cfTryCStr(xTempTbl(34,0))
		apcurPrevNewTenpoBaika			 =  cfTryCStr(xTempTbl(35,0))
		
		apintCurrent_TankaTani			 = cfTryCInt(xTempTbl(36,0), 0)
		apintCurrent_DecimalHacchu		 = cfTryCInt(xTempTbl(37,0), P_CON_DECIMAL_HACCHU_TRUE)
		apintCurrent_TaxKubun			 = cfTryCInt(xTempTbl(38,0), P_CON_TAX_KUBUN_SOTOZEI)
		apintCurrent_HacchuKubun		 = cfTryCInt(xTempTbl(39,0), P_CON_HACCHU_KUBUN_NORMAL)
		apintCurrent_ButsuryuKubun		 = cfTryCInt(xTempTbl(40,0), P_CON_BUTSURYU_CHOKUSOU)
		apintCurrent_ShokuchiKubun		 = cfTryCInt(xTempTbl(41,0), P_CON_SHOKUCHI_KUBUN_IPPAN)
		apintCurrent_SoubahinKubun		 = cfTryCInt(xTempTbl(42,0), P_CON_SOUBAHIN_KUBUN_NORMAL)
		apcurCurrent_OldHonbuBaika				 =  cfTryCCur(xTempTbl(43,0), 0)
		apcurCurrent_OldTenpoBaika				 =  cfTryCCur(xTempTbl(44,0), 0)
		apintCurrent_OldTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(45,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apstrCurrent_NewTankaBeginDate			 = afTryCDate(xTempTbl(46,0))
		apcurCurrent_NewHonbuBaika				 =  cfTryCCur(xTempTbl(47,0), 0)
		apcurCurrent_NewTenpoBaika				 =  cfTryCCur(xTempTbl(48,0), 0)
		apintCurrent_NewTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(49,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apintCurrent_HacchuTani					 =  cfTryCInt(xTempTbl(50,0), 0)
		apcurCurrent_HacchuIrisu				 =  cfTryCCur(xTempTbl(51,0), 1)
		apstrCurrent_ShokuzaiBikou				 =  cfTryCStr(xTempTbl(52,0))
		apcurCurrent_PrevOldHonbuBaika			 =  cfTryCStr(xTempTbl(53,0))
		apcurCurrent_PrevOldTenpoBaika			 =  cfTryCStr(xTempTbl(54,0))
		apstrCurrent_PrevNewTankaBeginDate		 = afTryCDate(xTempTbl(55,0))
		apcurCurrent_PrevNewHonbuBaika			 =  cfTryCStr(xTempTbl(56,0))
		apcurCurrent_PrevNewTenpoBaika			 =  cfTryCStr(xTempTbl(57,0))
		
		If apblnUseNKaKubun Then
			xParameterList.Clear
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " [M_業者企業食材_単価].[業者本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注単位]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注入数]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者備考]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗旧単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗新単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[発注単位]"
			xSql = xSql & ",[M_業者企業食材_単価].[発注入数]"
			xSql = xSql & ",[M_業者企業食材_単価].[備考]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回店舗新売価]"
			xSql = xSql & " FROM [M_業者企業食材_単価]"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(2, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Shonin(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_2 = True
				apcurOldHonbuBaika_2					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_2					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_2					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_2					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_2						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_2						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_2					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_2				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_2				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_2				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_2				 = cfTryCCur(xTempTbl(14,0), 0)
				
				apcurCurrent_OldHonbuBaika_2			 = cfTryCCur(xTempTbl(15,0), 0)
				apcurCurrent_OldTenpoBaika_2			 = cfTryCCur(xTempTbl(16,0), 0)
				apintCurrent_OldTenpoTankaTekiyouKubun_2 = cfTryCInt(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurCurrent_NewHonbuBaika_2			 = cfTryCCur(xTempTbl(19,0), 0)
				apcurCurrent_NewTenpoBaika_2			 = cfTryCCur(xTempTbl(20,0), 0)
				apintCurrent_NewTenpoTankaTekiyouKubun_2 = cfTryCInt(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintCurrent_HacchuTani_2				 = cfTryCInt(xTempTbl(22,0), 0)
				apcurCurrent_HacchuIrisu_2				 = cfTryCCur(xTempTbl(23,0), 1)
				apstrCurrent_ShokuzaiBikou_2			 = cfTryCStr(xTempTbl(24,0))
				apcurCurrent_PrevOldHonbuBaika_2		 = cfTryCCur(xTempTbl(25,0), 0)
				apcurCurrent_PrevOldTenpoBaika_2		 = cfTryCCur(xTempTbl(26,0), 0)
				apcurCurrent_PrevNewHonbuBaika_2		 = cfTryCCur(xTempTbl(28,0), 0)
				apcurCurrent_PrevNewTenpoBaika_2		 = cfTryCCur(xTempTbl(29,0), 0)
            Case SQL_DATA_NONE
				apblnEnableTanka_2 = False
				apcurOldHonbuBaika_2					 = 0
				apcurOldTenpoBaika_2					 = 0
				apintOldTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_2					 = 0
				apcurNewTenpoBaika_2					 = 0
				apintNewTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_2						 = 0
				apcurHacchuIrisu_2						 = 1
				apstrShokuzaiBikou_2					 = ""
				apcurPrevOldHonbuBaika_2				 = 0
				apcurPrevOldTenpoBaika_2				 = 0
				apcurPrevNewHonbuBaika_2				 = 0
				apcurPrevNewTenpoBaika_2				 = 0
				
				apcurCurrent_OldHonbuBaika_2			 = apcurOldHonbuBaika_2
				apcurCurrent_OldTenpoBaika_2			 = apcurOldTenpoBaika_2
				apintCurrent_OldTenpoTankaTekiyouKubun_2 = apintOldTenpoTankaTekiyouKubun_2
				apcurCurrent_NewHonbuBaika_2			 = apcurNewHonbuBaika_2
				apcurCurrent_NewTenpoBaika_2			 = apcurNewTenpoBaika_2
				apcurCurrent_NewTenpoBaikaResult_2		 = apcurNewTenpoBaikaResult_2
				apintCurrent_NewTenpoTankaTekiyouKubun_2 = apintNewTenpoTankaTekiyouKubun_2
				apintCurrent_HacchuTani_2				 = apintHacchuTani_2
				apcurCurrent_HacchuIrisu_2				 = apcurHacchuIrisu_2
				apstrCurrent_ShokuzaiBikou_2			 = apstrShokuzaiBikou_2
				apcurCurrent_PrevOldHonbuBaika_2		 = apcurPrevOldHonbuBaika_2
				apcurCurrent_PrevOldTenpoBaika_2		 = apcurPrevOldTenpoBaika_2
				apcurCurrent_PrevNewHonbuBaika_2		 = apcurPrevNewHonbuBaika_2
				apcurCurrent_PrevNewTenpoBaika_2		 = apcurPrevNewTenpoBaika_2
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select
			
			xParameterList.Clear
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(3, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Shonin(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_3 = True
				apcurOldHonbuBaika_3					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_3					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_3					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_3					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_3						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_3						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_3					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_3				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_3				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_3				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_3				 = cfTryCCur(xTempTbl(14,0), 0)
				
				apcurCurrent_OldHonbuBaika_3			 = cfTryCCur(xTempTbl(15,0), 0)
				apcurCurrent_OldTenpoBaika_3			 = cfTryCCur(xTempTbl(16,0), 0)
				apintCurrent_OldTenpoTankaTekiyouKubun_3 = cfTryCInt(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurCurrent_NewHonbuBaika_3			 = cfTryCCur(xTempTbl(19,0), 0)
				apcurCurrent_NewTenpoBaika_3			 = cfTryCCur(xTempTbl(20,0), 0)
				apintCurrent_NewTenpoTankaTekiyouKubun_3 = cfTryCInt(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintCurrent_HacchuTani_3				 = cfTryCInt(xTempTbl(22,0), 0)
				apcurCurrent_HacchuIrisu_3				 = cfTryCCur(xTempTbl(23,0), 1)
				apstrCurrent_ShokuzaiBikou_3			 = cfTryCStr(xTempTbl(24,0))
				apcurCurrent_PrevOldHonbuBaika_3		 = cfTryCCur(xTempTbl(25,0), 0)
				apcurCurrent_PrevOldTenpoBaika_3		 = cfTryCCur(xTempTbl(26,0), 0)
				apcurCurrent_PrevNewHonbuBaika_3		 = cfTryCCur(xTempTbl(28,0), 0)
				apcurCurrent_PrevNewTenpoBaika_3		 = cfTryCCur(xTempTbl(29,0), 0)
            Case SQL_DATA_NONE
				apblnEnableTanka_3 = False
				apcurOldHonbuBaika_3					 = 0
				apcurOldTenpoBaika_3					 = 0
				apintOldTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_3					 = 0
				apcurNewTenpoBaika_3					 = 0
				apintNewTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_3						 = 0
				apcurHacchuIrisu_3						 = 1
				apstrShokuzaiBikou_3					 = ""
				apcurPrevOldHonbuBaika_3				 = 0
				apcurPrevOldTenpoBaika_3				 = 0
				apcurPrevNewHonbuBaika_3				 = 0
				apcurPrevNewTenpoBaika_3				 = 0
				
				apcurCurrent_OldHonbuBaika_3			 = apcurOldHonbuBaika_3
				apcurCurrent_OldTenpoBaika_3			 = apcurOldTenpoBaika_3
				apintCurrent_OldTenpoTankaTekiyouKubun_3 = apintOldTenpoTankaTekiyouKubun_3
				apcurCurrent_NewHonbuBaika_3			 = apcurNewHonbuBaika_3
				apcurCurrent_NewTenpoBaika_3			 = apcurNewTenpoBaika_3
				apcurCurrent_NewTenpoBaikaResult_3		 = apcurNewTenpoBaikaResult_3
				apintCurrent_NewTenpoTankaTekiyouKubun_3 = apintNewTenpoTankaTekiyouKubun_3
				apintCurrent_HacchuTani_3				 = apintHacchuTani_3
				apcurCurrent_HacchuIrisu_3				 = apcurHacchuIrisu_3
				apstrCurrent_ShokuzaiBikou_3			 = apstrShokuzaiBikou_3
				apcurCurrent_PrevOldHonbuBaika_3		 = apcurPrevOldHonbuBaika_3
				apcurCurrent_PrevOldTenpoBaika_3		 = apcurPrevOldTenpoBaika_3
				apcurCurrent_PrevNewHonbuBaika_3		 = apcurPrevNewHonbuBaika_3
				apcurCurrent_PrevNewTenpoBaika_3		 = apcurPrevNewTenpoBaika_3
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select
			
		End If
		
		afGetGyoshaShokuzaiData_Update_Shonin = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 7
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetGyoshaShokuzaiData_Update_Ichiran(ByVal vlngShokuzaiId, ByVal vintDataMode)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData_Update_Ichiran
'*  機能概要    : 業者食材データの取得処理(Update・一覧用)
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*              : ByVal vintDataMode       ：データモード(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetGyoshaShokuzaiData_Update_Ichiran = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業食材].[企業食材名称] AS 企業食材名称"
	xSql = xSql & ",[M_企業食材].[企業食材ｶﾅ名称] AS 企業食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[業者取扱開始日] AS 業者取扱開始日"
	xSql = xSql & ",[M_業者企業食材].[業者取扱終了日] AS 業者取扱終了日"
	xSql = xSql & ",[M_企業食材].[大分類CD] AS 大分類コード"
	xSql = xSql & ",[M_企業食材].[中分類CD] AS 中分類コード"
	xSql = xSql & ",VM_企業仕入先.仕入先CD AS 仕入先CD"
	xSql = xSql & ",VM_企業仕入先.仕入先略称 AS 仕入先名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材CD] AS 業者食材CD"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] AS 業者企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材ｶﾅ名称] AS 業者食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",[M_業者企業食材].[単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[相場品区分] AS 相場品区分"
	xSql = xSql & ",CASE WHEN [M_業者企業食材].[登録日付] IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END AS 仕入先発注区分"
	xSql = xSql & ",VM_企業仕入先.業者委任ﾌﾗｸﾞ"
	xSql = xSql & ",[M_業者企業食材].[本部旧売価] AS 本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[店舗旧売価] AS 店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[店舗旧単価適用区分] AS 店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[新単価開始日] AS 新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[本部新売価] AS 本部新売価"
	xSql = xSql & ",[M_業者企業食材].[店舗新売価] AS 店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[店舗新単価適用区分] AS 店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[発注単位] AS 発注単位"
	xSql = xSql & ",[M_業者企業食材].[発注入数] AS 発注入数"
	xSql = xSql & ",[M_業者企業食材].[備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[前回本部旧売価] AS 前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗旧売価] AS 前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回新単価開始日] AS 前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[前回本部新売価] AS 前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗新売価] AS 前回店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[業者小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[業者消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[業者物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[業者相場品区分] AS 相場品区分"
	xSql = xSql & ",[M_業者企業食材].[業者本部旧売価] AS 本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧売価] AS 店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧単価適用区分] AS 店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者新単価開始日] AS 新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者本部新売価] AS 本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新売価] AS 店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新単価適用区分] AS 店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注単位] AS 発注単位"
	xSql = xSql & ",[M_業者企業食材].[業者発注入数] AS 発注入数"
	xSql = xSql & ",[M_業者企業食材].[業者備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部旧売価] AS 前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗旧売価] AS 前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回新単価開始日] AS 前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部新売価] AS 前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗新売価] AS 前回店舗新売価"
	xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業食材].[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " AND [M_企業食材].[企業食材CD] = [M_業者企業食材].[企業食材CD]"
	xSql = xSql & " INNER JOIN VM_企業仕入先"
	xSql = xSql & " ON VM_企業仕入先.[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " AND VM_企業仕入先.[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Ichiran(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrKigyoShokuzaiName			 =  cfTryCStr(xTempTbl(0,0))
		apstrKigyoShokuzaiKanaName		 =  cfTryCStr(xTempTbl(1,0))
		apstrCurrent_UsableDateFrom		 = afTryCDate(xTempTbl(2,0))
		apstrCurrent_UsableDateTo		 = afTryCDate(xTempTbl(3,0))
		apintDaiBunruiCd				 =  cfTryCInt(xTempTbl(4,0), 0)
		apintChuBunruiCd				 =  cfTryCInt(xTempTbl(5,0), 0)
		aplngShiiresakiCd				 =  cfTryCLng(xTempTbl(6,0), 0)
		apstrShiiresakiName				 =  cfTryCStr(xTempTbl(7,0))
		apstrGyoshaShokuzaiCd			 =  cfTryCStr(xTempTbl(8,0))
		apstrGyoshaShokuzaiName			 =  cfTryCStr(xTempTbl(9,0))
		apstrGyoshaShokuzaiKanaName		 =  cfTryCStr(xTempTbl(10,0))
		apintHaisouPatternCd			 =  cfTryCInt(xTempTbl(11,0), 0)
		apintTankaTani					 =  cfTryCInt(xTempTbl(12,0), 0)
		apintDecimalHacchu				 =  cfTryCInt(xTempTbl(13,0), P_CON_DECIMAL_HACCHU_TRUE)
		apintTaxKubun					 =  cfTryCInt(xTempTbl(14,0), P_CON_TAX_KUBUN_SOTOZEI)
		apintHacchuKubun				 =  cfTryCInt(xTempTbl(15,0), P_CON_HACCHU_KUBUN_NORMAL)
		apintButsuryuKubun				 =  cfTryCInt(xTempTbl(16,0), P_CON_BUTSURYU_CHOKUSOU)
		apintShokuchiKubun				 =  cfTryCInt(xTempTbl(17,0), P_CON_SHOKUCHI_KUBUN_IPPAN)
		apintSoubahinKubun				 =  cfTryCInt(xTempTbl(18,0), P_CON_SOUBAHIN_KUBUN_NORMAL)
		apintShiiresakiHacchuKubun		 =  cfTryCInt(xTempTbl(19,0), P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT)
		apintGyoshaIninFlg				 =  cfTryCInt(xTempTbl(20,0), 0)
		apcurOldHonbuBaika				 =  cfTryCCur(xTempTbl(21,0), 0)
		apcurOldTenpoBaika				 =  cfTryCCur(xTempTbl(22,0), 0)
		apintOldTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(23,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apstrNewTankaBeginDate			 = afTryCDate(xTempTbl(24,0))
		apcurNewHonbuBaika				 =  cfTryCCur(xTempTbl(25,0), 0)
		apcurNewTenpoBaika				 =  cfTryCCur(xTempTbl(26,0), 0)
		apintNewTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(27,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apintHacchuTani					 =  cfTryCInt(xTempTbl(28,0), 0)
		apcurHacchuIrisu				 =  cfTryCCur(xTempTbl(29,0), 1)
		apstrShokuzaiBikou				 =  cfTryCStr(xTempTbl(30,0))
		apcurPrevOldHonbuBaika			 =  cfTryCStr(xTempTbl(31,0))
		apcurPrevOldTenpoBaika			 =  cfTryCStr(xTempTbl(32,0))
		apstrPrevNewTankaBeginDate		 = afTryCDate(xTempTbl(33,0))
		apcurPrevNewHonbuBaika			 =  cfTryCStr(xTempTbl(34,0))
		apcurPrevNewTenpoBaika			 =  cfTryCStr(xTempTbl(35,0))
		
		apintCurrent_TankaTani			 = cfTryCInt(xTempTbl(36,0), 0)
		apintCurrent_DecimalHacchu		 = cfTryCInt(xTempTbl(37,0), P_CON_DECIMAL_HACCHU_TRUE)
		apintCurrent_TaxKubun			 = cfTryCInt(xTempTbl(38,0), P_CON_TAX_KUBUN_SOTOZEI)
		apintCurrent_HacchuKubun		 = cfTryCInt(xTempTbl(39,0), P_CON_HACCHU_KUBUN_NORMAL)
		apintCurrent_ButsuryuKubun		 = cfTryCInt(xTempTbl(40,0), P_CON_BUTSURYU_CHOKUSOU)
		apintCurrent_ShokuchiKubun		 = cfTryCInt(xTempTbl(41,0), P_CON_SHOKUCHI_KUBUN_IPPAN)
		apintCurrent_SoubahinKubun		 = cfTryCInt(xTempTbl(42,0), P_CON_SOUBAHIN_KUBUN_NORMAL)
		apcurCurrent_OldHonbuBaika				 =  cfTryCCur(xTempTbl(43,0), 0)
		apcurCurrent_OldTenpoBaika				 =  cfTryCCur(xTempTbl(44,0), 0)
		apintCurrent_OldTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(45,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apstrCurrent_NewTankaBeginDate			 = afTryCDate(xTempTbl(46,0))
		apcurCurrent_NewHonbuBaika				 =  cfTryCCur(xTempTbl(47,0), 0)
		apcurCurrent_NewTenpoBaika				 =  cfTryCCur(xTempTbl(48,0), 0)
		apintCurrent_NewTenpoTankaTekiyouKubun	 =  cfTryCInt(xTempTbl(49,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		apintCurrent_HacchuTani					 =  cfTryCInt(xTempTbl(50,0), 0)
		apcurCurrent_HacchuIrisu				 =  cfTryCCur(xTempTbl(51,0), 1)
		apstrCurrent_ShokuzaiBikou				 =  cfTryCStr(xTempTbl(52,0))
		apcurCurrent_PrevOldHonbuBaika			 =  cfTryCStr(xTempTbl(53,0))
		apcurCurrent_PrevOldTenpoBaika			 =  cfTryCStr(xTempTbl(54,0))
		apstrCurrent_PrevNewTankaBeginDate		 = afTryCDate(xTempTbl(55,0))
		apcurCurrent_PrevNewHonbuBaika			 =  cfTryCStr(xTempTbl(56,0))
		apcurCurrent_PrevNewTenpoBaika			 =  cfTryCStr(xTempTbl(57,0))
		
		apcurOldTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
		apcurNewTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
		apcurCurrent_OldTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
		apcurCurrent_NewTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
		
		If apblnUseNKaKubun Then
			xParameterList.Clear
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " [M_業者企業食材_単価].[本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗旧単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[店舗新単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[発注単位]"
			xSql = xSql & ",[M_業者企業食材_単価].[発注入数]"
			xSql = xSql & ",[M_業者企業食材_単価].[備考]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[前回店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗旧単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者店舗新単価適用区分]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注単位]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者発注入数]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者備考]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗旧売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回新単価開始日]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回本部新売価]"
			xSql = xSql & ",[M_業者企業食材_単価].[業者前回店舗新売価]"
			xSql = xSql & " FROM [M_業者企業食材_単価]"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(2, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Ichiran(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_2 = True
				apcurOldHonbuBaika_2					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_2					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_2					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_2					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_2		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_2						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_2						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_2					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_2				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_2				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_2				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_2				 = cfTryCCur(xTempTbl(14,0), 0)
				
				apcurCurrent_OldHonbuBaika_2			 = cfTryCCur(xTempTbl(15,0), 0)
				apcurCurrent_OldTenpoBaika_2			 = cfTryCCur(xTempTbl(16,0), 0)
				apintCurrent_OldTenpoTankaTekiyouKubun_2 = cfTryCInt(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurCurrent_NewHonbuBaika_2			 = cfTryCCur(xTempTbl(19,0), 0)
				apcurCurrent_NewTenpoBaika_2			 = cfTryCCur(xTempTbl(20,0), 0)
				apintCurrent_NewTenpoTankaTekiyouKubun_2 = cfTryCInt(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintCurrent_HacchuTani_2				 = cfTryCInt(xTempTbl(22,0), 0)
				apcurCurrent_HacchuIrisu_2				 = cfTryCCur(xTempTbl(23,0), 1)
				apstrCurrent_ShokuzaiBikou_2			 = cfTryCStr(xTempTbl(24,0))
				apcurCurrent_PrevOldHonbuBaika_2		 = cfTryCCur(xTempTbl(25,0), 0)
				apcurCurrent_PrevOldTenpoBaika_2		 = cfTryCCur(xTempTbl(26,0), 0)
				apcurCurrent_PrevNewHonbuBaika_2		 = cfTryCCur(xTempTbl(28,0), 0)
				apcurCurrent_PrevNewTenpoBaika_2		 = cfTryCCur(xTempTbl(29,0), 0)
				
				apcurOldTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
				apcurNewTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
				apcurCurrent_OldTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
				apcurCurrent_NewTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
            Case SQL_DATA_NONE
				apblnEnableTanka_2 = False
				apcurOldHonbuBaika_2					 = 0
				apcurOldTenpoBaika_2					 = 0
				apintOldTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_2					 = 0
				apcurNewTenpoBaika_2					 = 0
				apintNewTenpoTankaTekiyouKubun_2		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_2						 = 0
				apcurHacchuIrisu_2						 = 1
				apstrShokuzaiBikou_2					 = ""
				apcurPrevOldHonbuBaika_2				 = 0
				apcurPrevOldTenpoBaika_2				 = 0
				apcurPrevNewHonbuBaika_2				 = 0
				apcurPrevNewTenpoBaika_2				 = 0
				
				apcurCurrent_OldHonbuBaika_2			 = apcurOldHonbuBaika_2
				apcurCurrent_OldTenpoBaika_2			 = apcurOldTenpoBaika_2
				apintCurrent_OldTenpoTankaTekiyouKubun_2 = apintOldTenpoTankaTekiyouKubun_2
				apcurCurrent_NewHonbuBaika_2			 = apcurNewHonbuBaika_2
				apcurCurrent_NewTenpoBaika_2			 = apcurNewTenpoBaika_2
				apcurCurrent_NewTenpoBaikaResult_2		 = apcurNewTenpoBaikaResult_2
				apintCurrent_NewTenpoTankaTekiyouKubun_2 = apintNewTenpoTankaTekiyouKubun_2
				apintCurrent_HacchuTani_2				 = apintHacchuTani_2
				apcurCurrent_HacchuIrisu_2				 = apcurHacchuIrisu_2
				apstrCurrent_ShokuzaiBikou_2			 = apstrShokuzaiBikou_2
				apcurCurrent_PrevOldHonbuBaika_2		 = apcurPrevOldHonbuBaika_2
				apcurCurrent_PrevOldTenpoBaika_2		 = apcurPrevOldTenpoBaika_2
				apcurCurrent_PrevNewHonbuBaika_2		 = apcurPrevNewHonbuBaika_2
				apcurCurrent_PrevNewTenpoBaika_2		 = apcurPrevNewTenpoBaika_2
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select
			
			xParameterList.Clear
			Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
			Call xParameterList.AddNumeric(3, 1, 0)					'食材ID枝番:Numeric(1, 0)

            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_Update_Ichiran(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				apblnEnableTanka_3 = True
				apcurOldHonbuBaika_3					 = cfTryCCur(xTempTbl(0,0), 0)
				apcurOldTenpoBaika_3					 = cfTryCCur(xTempTbl(1,0), 0)
				apintOldTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurNewHonbuBaika_3					 = cfTryCCur(xTempTbl(4,0), 0)
				apcurNewTenpoBaika_3					 = cfTryCCur(xTempTbl(5,0), 0)
				apintNewTenpoTankaTekiyouKubun_3		 = cfTryCInt(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintHacchuTani_3						 = cfTryCInt(xTempTbl(7,0), 0)
				apcurHacchuIrisu_3						 = cfTryCCur(xTempTbl(8,0), 1)
				apstrShokuzaiBikou_3					 = cfTryCStr(xTempTbl(9,0))
				apcurPrevOldHonbuBaika_3				 = cfTryCCur(xTempTbl(10,0), 0)
				apcurPrevOldTenpoBaika_3				 = cfTryCCur(xTempTbl(11,0), 0)
				apcurPrevNewHonbuBaika_3				 = cfTryCCur(xTempTbl(13,0), 0)
				apcurPrevNewTenpoBaika_3				 = cfTryCCur(xTempTbl(14,0), 0)
				
				apcurCurrent_OldHonbuBaika_3			 = cfTryCCur(xTempTbl(15,0), 0)
				apcurCurrent_OldTenpoBaika_3			 = cfTryCCur(xTempTbl(16,0), 0)
				apintCurrent_OldTenpoTankaTekiyouKubun_3 = cfTryCInt(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apcurCurrent_NewHonbuBaika_3			 = cfTryCCur(xTempTbl(19,0), 0)
				apcurCurrent_NewTenpoBaika_3			 = cfTryCCur(xTempTbl(20,0), 0)
				apintCurrent_NewTenpoTankaTekiyouKubun_3 = cfTryCInt(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
				apintCurrent_HacchuTani_3				 = cfTryCInt(xTempTbl(22,0), 0)
				apcurCurrent_HacchuIrisu_3				 = cfTryCCur(xTempTbl(23,0), 1)
				apstrCurrent_ShokuzaiBikou_3			 = cfTryCStr(xTempTbl(24,0))
				apcurCurrent_PrevOldHonbuBaika_3		 = cfTryCCur(xTempTbl(25,0), 0)
				apcurCurrent_PrevOldTenpoBaika_3		 = cfTryCCur(xTempTbl(26,0), 0)
				apcurCurrent_PrevNewHonbuBaika_3		 = cfTryCCur(xTempTbl(28,0), 0)
				apcurCurrent_PrevNewTenpoBaika_3		 = cfTryCCur(xTempTbl(29,0), 0)
				
				apcurOldTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
				apcurNewTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
				apcurCurrent_OldTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
				apcurCurrent_NewTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
            Case SQL_DATA_NONE
				apblnEnableTanka_3 = False
				apcurOldHonbuBaika_3					 = 0
				apcurOldTenpoBaika_3					 = 0
				apintOldTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apcurNewHonbuBaika_3					 = 0
				apcurNewTenpoBaika_3					 = 0
				apintNewTenpoTankaTekiyouKubun_3		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
				apintHacchuTani_3						 = 0
				apcurHacchuIrisu_3						 = 1
				apstrShokuzaiBikou_3					 = ""
				apcurPrevOldHonbuBaika_3				 = 0
				apcurPrevOldTenpoBaika_3				 = 0
				apcurPrevNewHonbuBaika_3				 = 0
				apcurPrevNewTenpoBaika_3				 = 0
				
				apcurCurrent_OldHonbuBaika_3			 = apcurOldHonbuBaika_3
				apcurCurrent_OldTenpoBaika_3			 = apcurOldTenpoBaika_3
				apintCurrent_OldTenpoTankaTekiyouKubun_3 = apintOldTenpoTankaTekiyouKubun_3
				apcurCurrent_NewHonbuBaika_3			 = apcurNewHonbuBaika_3
				apcurCurrent_NewTenpoBaika_3			 = apcurNewTenpoBaika_3
				apcurCurrent_NewTenpoBaikaResult_3		 = apcurNewTenpoBaikaResult_3
				apintCurrent_NewTenpoTankaTekiyouKubun_3 = apintNewTenpoTankaTekiyouKubun_3
				apintCurrent_HacchuTani_3				 = apintHacchuTani_3
				apcurCurrent_HacchuIrisu_3				 = apcurHacchuIrisu_3
				apstrCurrent_ShokuzaiBikou_3			 = apstrShokuzaiBikou_3
				apcurCurrent_PrevOldHonbuBaika_3		 = apcurPrevOldHonbuBaika_3
				apcurCurrent_PrevOldTenpoBaika_3		 = apcurPrevOldTenpoBaika_3
				apcurCurrent_PrevNewHonbuBaika_3		 = apcurPrevNewHonbuBaika_3
				apcurCurrent_PrevNewTenpoBaika_3		 = apcurPrevNewTenpoBaika_3
            Case Else
                'SQL_NG
				apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Set xParameterList = Nothing
				Exit Function
            End Select
			
		End If
		
		afGetGyoshaShokuzaiData_Update_Ichiran = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 7
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetFDBData()
'************************************************************************
'*  関数名      : Function afGetFDBData
'*  機能概要    : FDB関連データの取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetFDBData = False
	
	apstrRegistShohinInfo_GyosyaCd		 =  "0"
	apstrRegistShohinInfo_HyojiFlg		 =  "0"
	apstrRegistShohinInfo_MakerCd		 =  ""
	apstrRegistShohinInfo_MakerPrvCd	 =  ""
	apstrRegistShohinInfo_CmGoodsCd		 =  ""
	apstrRegistShohinInfo_hidITFCode	 =  ""
	apstrShowShohinInfo_GyosyaCd		 =  "0"
	apstrShowShohinInfo_MakerCd			 =  ""
	apstrShowShohinInfo_MakerPrvCd		 =  ""
	apstrShowShohinInfo_CmGoodsCd		 =  ""
	apstrShowShohinInfo_hidITFCode		 =  ""
	apintShowShohinInfo_FlgSecretHin	 =  0
	apintShowShohinInfo_FlgSecretKak	 =  0
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [メーカーコード]"
	xSql = xSql & ",[メーカープライベートコード]"
	xSql = xSql & ",[共通商品コード]"
	xSql = xSql & ",[ITFコード]"
	xSql = xSql & ",[FDBFLG]"
	xSql = xSql & ",[TBLFLG]"
	xSql = xSql & " FROM [M_FDB商品関連_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'業者CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFDBData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If cfTryCInt(xTempTbl(5,0), 0) = 0 Then
			'商品情報表示
			apblnShowShowShohinInfo = True
			apstrShowShohinInfo_GyosyaCd		 =  cfIIf(cfTryCInt(xTempTbl(4,0), 0) = 1, 0, aplngShiiresakiCd)
			apstrShowShohinInfo_MakerCd			 =  cfTryCStr(xTempTbl(0,0))
			apstrShowShohinInfo_MakerPrvCd		 =  cfTryCStr(xTempTbl(1,0))
			apstrShowShohinInfo_CmGoodsCd		 =  cfTryCStr(xTempTbl(2,0))
			apstrShowShohinInfo_hidITFCode		 =  cfTryCStr(xTempTbl(3,0))
			apintShowShohinInfo_FlgSecretHin	 =  0
			apintShowShohinInfo_FlgSecretKak	 =  0
		Else
			apstrRegistShohinInfo_GyosyaCd		 =  0
			apstrRegistShohinInfo_HyojiFlg		 =  1
			apstrRegistShohinInfo_MakerCd		 =  cfTryCStr(xTempTbl(0,0))
			apstrRegistShohinInfo_MakerPrvCd	 =  cfTryCStr(xTempTbl(1,0))
			apstrRegistShohinInfo_CmGoodsCd		 =  cfTryCStr(xTempTbl(2,0))
			apstrRegistShohinInfo_hidITFCode	 =  cfTryCStr(xTempTbl(3,0))
		End If
		Set xParameterList = Nothing
		afGetFDBData = True
		Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	If apintUseSafetyFoodKubun = 1 Then
		'M_FDB商品関連を取得
		xParameterList.Clear()
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " M_FDB商品関連.メーカーコード"
		xSql = xSql & ",M_FDB商品関連.メーカープライベートコード"
		xSql = xSql & ",M_FDB商品関連.共通商品コード"
		xSql = xSql & ",M_FDB商品関連.ITFコード"
		xSql = xSql & ",M_FDB商品関連.FDBFLG"
		xSql = xSql & ",M_FDB公開商品.品質非公開ﾌﾗｸﾞ"
		xSql = xSql & ",M_FDB公開商品.価格非公開ﾌﾗｸﾞ"
		xSql = xSql & " FROM M_FDB公開商品"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "(SELECT M_FDB商品関連.* FROM M_FDB商品関連"
		xSql = xSql & " WHERE EXISTS"
		xSql = xSql & " (SELECT * FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
		xSql = xSql & "  WHERE M_FDB商品関連.業者CD = WK_TBL.業者CD"
		xSql = xSql & "  AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
		xSql = xSql & "  AND (WK_TBL.企業CD = ? OR WK_TBL.企業CD = 0)"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & "  HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
		xSql = xSql & " )"
		xSql = xSql & " AND M_FDB商品関連.業者CD = ?"
		xSql = xSql & " AND M_FDB商品関連.業者食材CD = ?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'業者CD:Numeric(8, 0)
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
		xSql = xSql & ") AS M_FDB商品関連"
		xSql = xSql & " ON M_FDB公開商品.業者CD = CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END"
		xSql = xSql & " AND M_FDB公開商品.メーカーコード = M_FDB商品関連.メーカーコード"
		xSql = xSql & " AND M_FDB公開商品.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
		xSql = xSql & " AND M_FDB公開商品.共通商品コード = M_FDB商品関連.共通商品コード"
		xSql = xSql & " LEFT JOIN M_FDBASPIT使用期間"
		xSql = xSql & " ON M_FDB公開商品.業者CD = M_FDBASPIT使用期間.業者CD"
		xSql = xSql & " AND M_FDB公開商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
		xSql = xSql & " AND M_FDB公開商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
		xSql = xSql & " AND M_FDB公開商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
		xSql = xSql & " WHERE (M_FDB公開商品.企業CD = 0 OR M_FDB公開商品.企業CD = ?)"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = '' THEN '0000/00/00' ELSE M_FDBASPIT使用期間.ASPIT使用開始日 END <= ?"
		xSql = xSql & " AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = '' THEN '9999/99/99' ELSE M_FDBASPIT使用期間.ASPIT使用終了日 END >= ?"
		Call xParameterList.AddVarchar(Format(now(),"yyyy/mm/dd"), 10)	'システム日付:Varchar(10)
		Call xParameterList.AddVarchar(Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd"), 10)	'前年同日:Varchar(10)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFDBData(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'商品情報表示
			apblnShowShowShohinInfo = True
			apstrShowShohinInfo_GyosyaCd		 =  cfIIf(cfTryCInt(xTempTbl(4,0), 0) = 1, 0, aplngShiiresakiCd)
			apstrShowShohinInfo_MakerCd			 =  cfTryCStr(xTempTbl(0,0))
			apstrShowShohinInfo_MakerPrvCd		 =  cfTryCStr(xTempTbl(1,0))
			apstrShowShohinInfo_CmGoodsCd		 =  cfTryCStr(xTempTbl(2,0))
			apstrShowShohinInfo_hidITFCode		 =  cfTryCStr(xTempTbl(3,0))
			apintShowShohinInfo_FlgSecretHin	 =  cfTryCInt(xTempTbl(5,0), 0)
			apintShowShohinInfo_FlgSecretKak	 =  cfTryCInt(xTempTbl(6,0), 0)
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
			apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select

	End If
	Set xParameterList = Nothing
	
	afGetFDBData = True
	
End Function


Function afGetShiiresakiOptionalHaisouPattern(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetShiiresakiOptionalHaisouPattern
'*  機能概要    : 仕入先追加配送パターンの取得処理
'*  引数        : ByVal vlngShokuzaiId    ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetShiiresakiOptionalHaisouPattern = False
	apstrOptionalHaisouPattern = ""
	apstrOptionalHaisouPatternName = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",CASE [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '') END AS 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM [M_仕入先追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8,0)
	xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = [M_仕入先追加配送ﾊﾟﾀｰﾝ].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " WHERE [M_仕入先追加配送ﾊﾟﾀｰﾝ].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresakiOptionalHaisouPattern(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
			If xIdx > 0 Then
				apstrOptionalHaisouPattern = apstrOptionalHaisouPattern & ","
				apstrOptionalHaisouPatternName = apstrOptionalHaisouPatternName & ", "
			End If
			apstrOptionalHaisouPattern = apstrOptionalHaisouPattern & xTempTbl(0, xIdx)
			apstrOptionalHaisouPatternName = apstrOptionalHaisouPatternName & xTempTbl(1, xIdx)
		Next
		afGetShiiresakiOptionalHaisouPattern = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogDebug_Param("afGetShiiresakiOptionalHaisouPattern(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
		afGetShiiresakiOptionalHaisouPattern = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetHonbuOptionalHaisouPattern(ByVal vlngShokuzaiId, ByVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : Function afGetHonbuOptionalHaisouPattern
'*  機能概要    : 配送部門追加配送パターンの取得処理
'*  引数        : ByVal vlngShokuzaiId    ：食材ID(IN)
'*              : ByVal vstrKigyoShokuzaiCd ：企業食材CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetHonbuOptionalHaisouPattern = False
	apstrHonbuOptionalHaisouPattern = ""
	apstrHonbuOptionalHaisouPatternName = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [M_配送部門追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",CASE [M_配送部門追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '') END AS 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM [M_配送部門追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " ON [M_配送ﾊﾟﾀｰﾝ].[企業CD] = [M_配送部門追加配送ﾊﾟﾀｰﾝ].[企業CD]"
	xSql = xSql & " AND [M_配送ﾊﾟﾀｰﾝ].[配送部門CD] = ?"
	Call xParameterList.AddNumeric(0, 4, 0)						'配送部門CD:Numeric(4, 0)
	xSql = xSql & " AND [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " WHERE [M_配送部門追加配送ﾊﾟﾀｰﾝ].[企業CD] = ?"
	xSql = xSql & " AND [M_配送部門追加配送ﾊﾟﾀｰﾝ].[企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8,0)
	Call xParameterList.AddVarchar(vstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHonbuOptionalHaisouPattern(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
			If xIdx > 0 Then
				apstrHonbuOptionalHaisouPattern = apstrHonbuOptionalHaisouPattern & ","
				apstrHonbuOptionalHaisouPatternName = apstrHonbuOptionalHaisouPatternName & ", "
			End If
			apstrHonbuOptionalHaisouPattern = apstrHonbuOptionalHaisouPattern & xTempTbl(0, xIdx)
			apstrHonbuOptionalHaisouPatternName = apstrHonbuOptionalHaisouPatternName & xTempTbl(1, xIdx)
		Next
		afGetHonbuOptionalHaisouPattern = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogDebug_Param("afGetHonbuOptionalHaisouPattern(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
		afGetHonbuOptionalHaisouPattern = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function


'******
'*----- リスト取得系の関数群
'******

Function afCreateWork(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afCreateWork
'*  機能概要    : ワーク作成処理（初回）
'*  引数        : ByVal vstrCreateDate：作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afCreateWork = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [WTM_使用食材設定]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時:Varchar(19)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateWork(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Or _
	   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [WTM_使用食材設定] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[名称]"
		xSql = xSql & ",[使用設定]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ",[表示ﾌﾗｸﾞ]"
		xSql = xSql & ")"
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS [SESSIONID]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
		xSql = xSql & ",? AS [作成日時]"
		Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時:Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",0 AS [店舗CD]"
		xSql = xSql & ",[業態名称] AS [名称]"
		If apstrKigyoShokuzaiCd = "" Then
			xSql = xSql & ",1 AS [使用設定]"
			xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
		Else
			xSql = xSql & ",CASE WHEN EXISTS"
			xSql = xSql & "(SELECT * FROM [M_使用食材選択]"
			xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = [M_業態].[企業CD]"
			xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [M_業態].[業態CD]"
			xSql = xSql & " AND [M_使用食材選択].[区分] = 0"
			xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
			xSql = xSql & ") THEN 0 ELSE 1 END AS [使用設定]"
			xSql = xSql & ",CASE WHEN EXISTS"
			xSql = xSql & "(SELECT * FROM [M_使用食材選択]"
			xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = [M_業態].[企業CD]"
			xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [M_業態].[業態CD]"
			xSql = xSql & " AND [M_使用食材選択].[区分] = 0"
			xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
			xSql = xSql & ") THEN 0 ELSE 1 END AS [選択ﾌﾗｸﾞ]"
		End If
		xSql = xSql & ",1 AS [表示ﾌﾗｸﾞ]"
		xSql = xSql & " FROM [M_業態]"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8,0)
		
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateWork(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function
        End If
	End If
	
	If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_TENPO Or _
	   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [WTM_使用食材設定] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[名称]"
		xSql = xSql & ",[使用設定]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ",[表示ﾌﾗｸﾞ]"
		xSql = xSql & ")"
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS [SESSIONID]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
		xSql = xSql & ",? AS [作成日時]"
		Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時:Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[店舗名称] AS [名称]"
		If apstrKigyoShokuzaiCd = "" Then
			xSql = xSql & ",1 AS [使用設定]"
			xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
		Else
			xSql = xSql & ",CASE WHEN EXISTS"
			xSql = xSql & "(SELECT * FROM [M_使用食材選択]"
			xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = [M_店舗].[企業CD]"
			xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [M_店舗].[店舗CD]"
			xSql = xSql & " AND [M_使用食材選択].[区分] = 1"
			xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
			xSql = xSql & ") THEN 0 ELSE 1 END AS [使用設定]"
			xSql = xSql & ",CASE WHEN EXISTS"
			xSql = xSql & "(SELECT * FROM [M_使用食材選択]"
			xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = [M_店舗].[企業CD]"
			xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [M_店舗].[店舗CD]"
			xSql = xSql & " AND [M_使用食材選択].[区分] = 1"
			xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
			xSql = xSql & ") THEN 0 ELSE 1 END AS [選択ﾌﾗｸﾞ]"
		End If
		xSql = xSql & ",1 AS [表示ﾌﾗｸﾞ]"
		xSql = xSql & " FROM [M_店舗]"
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
		
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateWork(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function
        End If
	End If
	Set xParameterList = Nothing
	
	If Not afUpdateWork_GyotaiCheck(vstrCreateDate, xResultCode) Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode),G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Function
	End If
	
	afCreateWork = True
	
End Function

Function afUpdateForCreateWork(ByVal vstrWorkCreateDate, _
							   ByVal vintShiyouShokuzaiSetteiKubun, _
							   ByVal vintShokuzaiUseSelect, _
							   ByVal vintCodeFrom, _
							   ByVal vintCodeTo, _
							   ByVal vstrName, _
							   ByVal vintMethod, _
                               ByRef rErrorCode)
'************************************************************************
'*  関数名      : Function afUpdateForCreateWork
'*  機能概要    : ワーク作成処理（検索時）
'*  引数        : ByVal vstrWorkCreateDate            : ワーク作成日時(IN)
'*              : ByVal vintShiyouShokuzaiSetteiKubun : 使用食材設定区分(IN)
'*              : ByVal vintShokuzaiUseSelect         : 食材使用選択(IN)
'*              : ByVal vintCodeFrom                  : コードFrom(IN)
'*              : ByVal vintCodeTo                    : コードTo(IN)
'*              : ByVal vstrName                      : 名称(IN)
'*              : ByVal vintMethod                    : 名称指定方法(IN)
'*              : ByRef rErrorCode                    : エラーコード
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afUpdateForCreateWork = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "UPDATE [WTM_使用食材設定] SET"
	xSql = xSql & " [選択ﾌﾗｸﾞ] = [WTM_使用食材設定].[使用設定]"
	xSql = xSql & ",[表示ﾌﾗｸﾞ] = CASE WHEN "
	If vintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Then
		xSql = xSql & " [業態CD] BETWEEN ? AND ?"
	Else
		xSql = xSql & " [店舗CD] BETWEEN ? AND ?"
	End If
	Call xParameterList.AddNumeric(vintCodeFrom, 4, 0)			'コードFrom…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintCodeTo, 4, 0)			'コードTo…Numeric(4, 0)
	Select Case vintShokuzaiUseSelect
	Case P_CON_SHOKUZAI_USE_SELECT_NONE
		xSql = xSql & " AND [WTM_使用食材設定].[使用設定] = ?"
		Call xParameterList.AddNumeric(0, 1, 0)					'使用設定…Numeric(1, 0)
	Case P_CON_SHOKUZAI_USE_SELECT_SELECTED
		xSql = xSql & " AND [WTM_使用食材設定].[使用設定] = ?"
		Call xParameterList.AddNumeric(1, 1, 0)					'使用設定…Numeric(1, 0)
	Case P_CON_SHOKUZAI_USE_SELECT_ALL
	End Select
	If vstrName <> "" Then
		If vintMethod = P_CON_NAME_METHOD_EXACT_MATCH Then
			xSql = xSql & " AND [WTM_使用食材設定].[名称] = ?"
			Call xParameterList.AddVarchar(vstrName, 50)		'名称…Numeric(4, 0)
		Else
			xSql = xSql & " AND [WTM_使用食材設定].[名称] LIKE ?"
			Select Case vintMethod
			Case P_CON_NAME_METHOD_FUZZY_SEARCH
				Call xParameterList.AddVarchar("%" & vstrName & "%", 52)	'名称…Numeric(4, 0)
			Case P_CON_NAME_METHOD_PREFIX_MATCH
				Call xParameterList.AddVarchar(vstrName & "%", 51)			'名称…Numeric(4, 0)
			Case P_CON_NAME_METHOD_SUFFIX_MATCH
				Call xParameterList.AddVarchar("%" & vstrName, 51)			'名称…Numeric(4, 0)
			End Select
		End If
	End If
	xSql = xSql & " THEN 1 ELSE 0 END"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)	'作成日時…Varchar(19)
	'UPDATE実行
    rErrorCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If rErrorCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	If Not afUpdateWork_GyotaiCheck(vstrWorkCreateDate, rErrorCode) Then
		Exit Function
	End If
	
	afUpdateForCreateWork = True
	
End Function

Function afGetWorkDataList(ByRef rResultTbl, ByRef rRcdCount, ByRef rRcdNumber, _
						   ByVal vPageHoukou, _
						   ByVal vMax, _
						   ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : ワークデータ取得処理
'*  引数        : ByRef rResultTbl                    : 結果が格納される配列(OUT)
'*              : ByRef rRcdCount                     : 検索結果レコード数(OUT)
'*              : ByRef rRcdNumber                    : 検索開始レコード位置(IN/OUT)
'*              : ByVal vPageHoukou                   : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vMax                          : 1ページ最大表示件数(IN)
'*              : ByVal vstrWorkCreateDate            : ワーク作成日時(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[名称]"
	xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	xSql = xSql & ",[業態選択ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [WTM_使用食材設定]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)		'作成日時:Varchar(19)
	xSql = xSql & " AND [表示ﾌﾗｸﾞ] = 1"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [企業CD]"
	If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Or _
	   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
		xSql = xSql & ",[業態CD]"
	End If
	xSql = xSql & ",[店舗CD]"
	'SQL実行
	afGetWorkDataList = cfSelectPageData_CPT(xSql, _
											xParameterList, _
											vPageHoukou, _
											vMax, _
											rRcdNumber, _
											rRcdCount, _
											rResultTbl, _
											"afGetWorkDataList(function_vbs.asp)", _
											apstrLogName, _
											apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afUpdateWork(ByVal vstrWorkCreateDate, ByVal vstrCheckDataList, ByRef rErrorCode)
'************************************************************************
'*  関数名      : Function afUpdateWork
'*  機能概要    : ワーク更新処理
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時(IN)
'*              : ByVal vstrCheckDataList  ：選択データリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
    Dim xResultCode
	
	afUpdateWork = False
	
	Set xParameterList = New ParameterList
	
	For Each xItem In Split(vstrCheckDataList, ",")
		xArray = Split(xItem, ":")
		
		'SQL文
		xSql = "UPDATE [WTM_使用食材設定] SET"
		xSql = xSql & " [選択ﾌﾗｸﾞ] = ?"
		Call xParameterList.AddNumeric(Trim(xArray(2)), 1, 0)	'選択ﾌﾗｸﾞ…Numeric(1, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)	'作成日時…Varchar(19)
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [業態CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(xArray(0)), 4, 0)	'業態CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(Trim(xArray(1)), 4, 0)	'店舗CD…Numeric(4, 0)
		'UPDATE実行
        rErrorCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If rErrorCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Exit Function
        End If

		xParameterList.Clear()
	Next
	
	If Not afUpdateWork_GyotaiCheck(vstrWorkCreateDate, rErrorCode) Then
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork = True
	
End Function

Function afUpdateWork_GyotaiCheck(ByVal vstrWorkCreateDate, ByRef rErrorCode)
'************************************************************************
'*  関数名      : Function afUpdateWork_GyotaiCheck
'*  機能概要    : ワーク更新処理
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時(IN)
'*              : ByVal vstrCheckDataList  ：選択データリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
    Dim xResultCode
	
	afUpdateWork_GyotaiCheck = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "UPDATE [WTM_使用食材設定] SET"
	xSql = xSql & " [業態選択ﾌﾗｸﾞ] = 業態設定.[選択ﾌﾗｸﾞ]"
	xSql = xSql & " FROM (SELECT * FROM [WTM_使用食材設定] WHERE [店舗CD] = 0) AS 業態設定"
	xSql = xSql & " WHERE [WTM_使用食材設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_使用食材設定].[作成日時] = ?"
	xSql = xSql & " AND 業態設定.[SESSIONID] = [WTM_使用食材設定].[SESSIONID]"
	xSql = xSql & " AND 業態設定.[作成日時] = [WTM_使用食材設定].[作成日時]"
	xSql = xSql & " AND 業態設定.[企業CD] = [WTM_使用食材設定].[企業CD]"
	xSql = xSql & " AND 業態設定.[業態CD] = [WTM_使用食材設定].[業態CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)	'作成日時…Varchar(19)
	'UPDATE実行
    rErrorCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_GyotaiCheck(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If rErrorCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afUpdateWork_GyotaiCheck = True
	
End Function

Function afGetShiiresakiDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetShiiresakiDataList
'*  機能概要    : 仕入先リストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetShiiresakiDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [仕入先CD]"
	xSql = xSql & ",[仕入先略称]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[新規登録権限区分] = 2"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[仕入先CD] = 0"
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[新規登録権限区分] = 2"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_食材登録ﾙｰﾙ] AS 特定ルール WITH(NOLOCK)"
	xSql = xSql & " WHERE 特定ルール.[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND 特定ルール.[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [仕入先CD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetShiiresakiDataList(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetShiiresakiDataList = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogDebug_Param("afGetShiiresakiDataList(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
        apintDefault_ErrCd = 8
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetTaniDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetTaniDataList
'*  機能概要    : 単位データリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetTaniDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [単位CD]"
	xSql = xSql & ",[単位名称]"
	xSql = xSql & " FROM [M_単位] WITH(NOLOCK)"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [単位CD]"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetTaniDataList(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetTaniDataList = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetTaniDataList(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintDefault_ErrCd = 4
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetTanabanDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetTanabanDataList
'*  機能概要    : 棚番データリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetTanabanDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [棚番CD]"
	xSql = xSql & ",[棚番名称]"
	xSql = xSql & " FROM [M_棚番] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [棚番CD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetTanabanDataList(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetTanabanDataList = True
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetTanabanDataList = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetHaisouPatternDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetHaisouPatternDataList
'*  機能概要    : 配送パターンリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetHaisouPatternDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",0 AS ステータス"
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [配送部門CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝCD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(0, 4, 0)						'配送部門CD:Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetHaisouPatternDataList(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetHaisouPatternDataList = True
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetHaisouPatternDataList = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetRejectReasonList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetRejectReasonList
'*  機能概要    : 単位データリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetRejectReasonList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [却下理由CD]"
	xSql = xSql & ",[却下理由省略表示]"
	xSql = xSql & ",[却下理由全文]"
	xSql = xSql & " FROM [M_却下理由テンプレート] WITH(NOLOCK)"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [却下理由CD]"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetRejectReasonList(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetRejectReasonList = True
    Case SQL_DATA_NONE
		'Call csOutputSqlLogError_Param("afGetRejectReasonList(function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		afGetRejectReasonList = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function



'******
'*----- 名称取得の関数群
'******

Function afGetDaiBunruiName(ByVal vintDaiBunruiCd, ByRef rstrDaiBunruiName)
'************************************************************************
'*  関数名      : Function afGetDaiBunruiName
'*  機能概要    : 大分類名称を取得
'*  引数        : ByVal vintDaiBunruiCd   : 大分類CD(IN)
'*              : ByRef rstrDaiBunruiName : 大分類名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetDaiBunruiName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [大分類名称]"
	xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [大分類CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintDaiBunruiCd, 4, 0)			'大分類CD:Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrDaiBunruiName, "afGetDaiBunruiName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetDaiBunruiName = True
    Case SQL_DATA_NONE
		rstrDaiBunruiName = ""
		afGetDaiBunruiName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetChuBunruiName(ByVal vintDaiBunruiCd, ByVal vintChuBunruiCd, ByRef rstrChuBunruiName)
'************************************************************************
'*  関数名      : Function afGetChuBunruiName
'*  機能概要    : 中分類名称を取得
'*  引数        : ByVal vintDaiBunruiCd   : 大分類CD(IN)
'*              : ByVal vintChuBunruiCd   : 中分類CD(IN)
'*              : ByRef rstrChuBunruiName : 中分類名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetChuBunruiName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [中分類名称]"
	xSql = xSql & " FROM [M_中分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [大分類CD] = ?"
	xSql = xSql & " AND [中分類CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintDaiBunruiCd, 4, 0)			'大分類CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vintChuBunruiCd, 4, 0)			'中分類CD:Numeric(4, 0)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrChuBunruiName, "afGetChuBunruiName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetChuBunruiName = True
    Case SQL_DATA_NONE
		rstrChuBunruiName = "選択無し"
		afGetChuBunruiName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetTanabanName(ByVal vintTanabanCd, ByRef rstrTanabanName)
'************************************************************************
'*  関数名      : Function afGetTanabanName
'*  機能概要    : 棚番名称を取得
'*  引数        : ByVal vintTanabanCd   : 棚番CD(IN)
'*              : ByRef rstrTanabanName : 棚番名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetTanabanName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [棚番名称]"
	xSql = xSql & " FROM [M_棚番] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [棚番CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintTanabanCd, 4, 0)				'棚番CD:Numeric(4, 0)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrTanabanName, "afGetTanabanName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetTanabanName = True
    Case SQL_DATA_NONE
		rstrTanabanName = "選択無し"
		afGetTanabanName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetShiiresakiName(ByVal vlngShiiresakiCd, ByRef rstrShiiresakiName)
'************************************************************************
'*  関数名      : Function afGetShiiresakiName
'*  機能概要    : 仕入先名称を取得
'*  引数        : ByVal vlngShiiresakiCd   : 仕入先CD(IN)
'*              : ByRef rstrShiiresakiName : 仕入先名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetShiiresakiName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [仕入先略称]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrShiiresakiName, "afGetShiiresakiName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetShiiresakiName = True
    Case SQL_DATA_NONE
		rstrShiiresakiName = ""
		afGetShiiresakiName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetShiiresakiHaisouPatternName(ByVal vlngShiiresakiCd, ByVal vintHaisouPatternCd, ByRef rstrHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetShiiresakiHaisouPatternName
'*  機能概要    : 仕入先配送パターン名称を取得
'*  引数        : ByVal vlngShiiresakiCd      : 仕入先CD(IN)
'*              : ByVal vintHaisouPatternCd   : 配送パターンCD(IN)
'*              : ByRef rstrHaisouPatternName : 配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetShiiresakiHaisouPatternName = False
	
Call csOutputLogDebug("afGetShiiresakiHaisouPatternName(function_vbs.asp)", "vintHaisouPatternCd=" & vintHaisouPatternCd, apblnConst_DebugMode)
	If vintHaisouPatternCd = 0 Then
		rstrHaisouPatternName = "基本配送"
		afGetShiiresakiHaisouPatternName = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintHaisouPatternCd, 4, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrHaisouPatternName, "afGetShiiresakiHaisouPatternName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetShiiresakiHaisouPatternName = True
    Case SQL_DATA_NONE
		rstrHaisouPatternName = "基本配送"
		afGetShiiresakiHaisouPatternName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetOptionalShiiresakiHaisouPatternName(ByVal vlngShiiresakiCd, ByVal vstrOptionalHaisouPattern, ByRef rstrOptionalHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetOptionalShiiresakiHaisouPatternName
'*  機能概要    : 追加仕入先配送パターン名称を取得
'*  引数        : ByVal vlngShiiresakiCd              : 仕入先CD(IN)
'*              : ByVal vstrOptionalHaisouPattern     : 追加配送パターン(IN)
'*              : ByRef rstrOptionalHaisouPatternName : 追加配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afGetOptionalShiiresakiHaisouPatternName = False
	
	rstrOptionalHaisouPatternName = ""
	If vstrOptionalHaisouPattern = "" Then
		afGetOptionalShiiresakiHaisouPatternName = True
		Exit Function
	End If
	
	xArray = Split(vstrOptionalHaisouPattern, ",")
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] IN ("
	For xIdx = 0 To UBound(xArray)
		If xIdx > 0 Then
			xSql = xSql & ", "
		End If
		xSql = xSql & "?"
		Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		If rstrOptionalHaisouPatternName = "" And Trim(xArray(xIdx)) = "0" Then
			rstrOptionalHaisouPatternName = "基本配送"
		End If
	Next
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetOptionalShiiresakiHaisouPatternName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To xTempCnt - 1
			If rstrOptionalHaisouPatternName <> "" Then
				rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & ", "
			End If
			rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & xTempTbl(0, xIdx)
		Next
		
		afGetOptionalShiiresakiHaisouPatternName = True
    Case SQL_DATA_NONE
        afGetOptionalShiiresakiHaisouPatternName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetHaisouPatternName(ByVal vintHaisouPatternCd, ByRef rstrHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetHaisouPatternName
'*  機能概要    : 配送パターン名称を取得
'*  引数        : ByVal vintHaisouPatternCd   : 配送パターンCD(IN)
'*              : ByRef rstrHaisouPatternName : 配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetHaisouPatternName = False
	
	If vintHaisouPatternCd = 0 Then
		rstrHaisouPatternName = "基本配送"
		afGetHaisouPatternName = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [配送部門CD] = ?"
	xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(0, 4, 0)						'配送部門CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHaisouPatternCd, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrHaisouPatternName, "afGetHaisouPatternName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetHaisouPatternName = True
    Case SQL_DATA_NONE
		rstrHaisouPatternName = "基本配送"
		afGetHaisouPatternName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetOptionalHaisouPatternName(ByVal vstrOptionalHaisouPattern, ByRef rstrOptionalHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetOptionalHaisouPatternName
'*  機能概要    : 追加配送パターン名称を取得
'*  引数        : ByVal vstrOptionalHaisouPattern     : 追加配送パターン(IN)
'*              : ByRef rstrOptionalHaisouPatternName : 追加配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afGetOptionalHaisouPatternName = False
	rstrOptionalHaisouPatternName = ""
	
	If vstrOptionalHaisouPattern = "" Then
		afGetOptionalHaisouPatternName = True
		Exit Function
	End If
	
	xArray = Split(vstrOptionalHaisouPattern, ",")
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [配送部門CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(0, 4, 0)						'配送部門CD:Numeric(4, 0)
	xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] IN ("
	For xIdx = 0 To UBound(xArray)
		If xIdx > 0 Then
			xSql = xSql & ", "
		End If
		xSql = xSql & "?"
		Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		If rstrOptionalHaisouPatternName = "" And Trim(xArray(xIdx)) = "0" Then
			rstrOptionalHaisouPatternName = "基本配送"
		End If
	Next
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetOptionalHaisouPatternName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To xTempCnt - 1
			If rstrOptionalHaisouPatternName <> "" Then
				rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & ", "
			End If
			rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & xTempTbl(0, xIdx)
		Next
		
		afGetOptionalHaisouPatternName = True
    Case SQL_DATA_NONE
        afGetOptionalHaisouPatternName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetHaisouBumonCd(ByVal vintHaisouBumonIdx, ByRef rintHaisouBumonCd)
'************************************************************************
'*  関数名      : Function afGetHaisouBumonCd
'*  機能概要    : 配送部門CDを取得
'*  引数        : ByVal vintHaisouBumonIdx : 配送部門(IN)
'*              : ByRef rintHaisouBumonCd  : 配送部門CD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetHaisouBumonCd = False
	
	If vintHaisouBumonIdx = 0 Then
		rintHaisouBumonCd = 0
		afGetHaisouBumonCd = True
		Exit Function
	End If
	
	If vintHaisouBumonIdx = 9999 Then
		rintHaisouBumonCd = 9999
		afGetHaisouBumonCd = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_店舗].[店舗CD]"
	xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, aplngLogonKigyoCd, vintHaisouBumonIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rintHaisouBumonCd, "afGetHaisouBumonCd(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintHaisouBumonCd = CInt(rintHaisouBumonCd)
		afGetHaisouBumonCd = True
    Case SQL_DATA_NONE
		rintHaisouBumonCd = 0
		afGetHaisouBumonCd = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    	
	Set xParameterList = Nothing
	
End Function

Function afGetHaisouBumonName(ByVal vintHaisouBumonIdx, ByRef rstrHaisouBumonName)
'************************************************************************
'*  関数名      : Function afGetHaisouBumonName
'*  機能概要    : 配送部門名称を取得
'*  引数        : ByVal vintHaisouBumonIdx  : 配送部門(IN)
'*              : ByRef rstrHaisouBumonName : 配送部門名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetHaisouBumonName = False
	
	If vintHaisouBumonIdx = 0 Then
		rstrHaisouBumonName = "選択無し"
		afGetHaisouBumonName = True
		Exit Function
	End If
	
	If vintHaisouBumonIdx = 9999 Then
		rstrHaisouBumonName = "配送部門（店舗設定）"
		afGetHaisouBumonName = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, aplngLogonKigyoCd, vintHaisouBumonIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrHaisouBumonName, "afGetHaisouBumonName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetHaisouBumonName = True
    Case SQL_DATA_NONE
		rstrHaisouBumonName = ""
		afGetHaisouBumonName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    	
	Set xParameterList = Nothing
	
End Function

Function afGetTaniName(ByVal vintTaniCd, ByRef rstrTaniName)
'************************************************************************
'*  関数名      : Function afGetTaniName
'*  機能概要    : 単位名称を取得
'*  引数        : ByVal vintTaniCd   : 単位CD(IN)
'*              : ByRef rstrTaniName : 単位名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetTaniName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [単位名称]"
	xSql = xSql & " FROM [M_単位] WITH(NOLOCK)"
	xSql = xSql & " WHERE [単位CD] = ?"
	Call xParameterList.AddNumeric(vintTaniCd, 4, 0)	'単位CD:Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrTaniName, "afGetTaniName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetTaniName = True
    Case SQL_DATA_NONE
		rstrTaniName = ""
		afGetTaniName = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function


'******
'*----- 変換系の関数群（DBアクセスなし）
'******

Function afTryCDate(ByVal vValue)
'************************************************************************
'*  関数名      : Function afTryCDate
'*  機能概要    : vValueがNull or "9999/99/99"の場合に""を返却する
'*  引数        : vValue:元の値
'*  戻り値      : CStr(vValue)、または""
'*  備考        :
'*  更新履歴    : Rev 13.11.8  新規作成 by 吉村
'************************************************************************
	vValue = "" & vValue
	If IsNull(vValue) Then
		afTryCDate = ""
	Else
		If vValue = "9999/99/99" Then
			afTryCDate = ""
		Else
			afTryCDate = CStr(vValue)
		End If
	End If
End Function

Function afRequestToDateCStr(ByVal vName)
'************************************************************************
'*  関数名      : Function afTryCDate
'*  機能概要    : vName+サフィックスで取得したRequest値を元に、日付文字列を返却する
'*  引数        : vName:Request名プレフィックス
'*  戻り値      : yyyy/MM/dd形式文字列、または""
'*  備考        :
'*  更新履歴    : Rev 13.11.8  新規作成 by 吉村
'************************************************************************
Dim xYear
Dim xMonth
Dim xDate
	xYear = Request("txt" & vName & "_Y")
	xMonth = Request("sel" & vName & "_M")
	xDate = Request("sel" & vName & "_D")
	If IsNull(xYear) Or IsNull(xDate) Or IsNull(xYear) Then
		afRequestToDateCStr = ""
	Else
		xYear = Replace(Replace(Trim(CStr(xYear)), """", ""), "'", "")
		If xYear = "" Or xMonth = "" Or xDate = "" Then
			afRequestToDateCStr = ""
		Else
			afRequestToDateCStr = xYear & "/" & xMonth & "/" & xDate
		End If
	End If
End Function


Function afFormatDateString(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatKingaku()
'*  機能概要    : 日付のフォーマット処理（9999/99/99を空白にするだけ）
'*  引数        : ByVal vstrDate : 日付
'*  戻り値      : 日付のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	afFormatDateString = cfIIf(vstrDate = P_CON_DATE_ALL_9, "", vstrDate)
End Function

Function afFormatKingaku(ByVal vcurKingaku)
'************************************************************************
'*  関数名      : Function afFormatKingaku()
'*  機能概要    : 金額のフォーマット処理
'*  引数        : ByVal vcurKingaku : 金額
'*  戻り値      : 金額のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	afFormatKingaku = FormatNumber(vcurKingaku, 2, -1, 0, -1)
End Function

Function afFormatDecimal(ByVal vcurRate, ByVal vintDec)
'************************************************************************
'*  関数名      : Function afFormatDecimal()
'*  機能概要    : 小数桁数指定のフォーマット処理
'*  引数        : ByVal vcurRate : 率
'*              : ByVal vintDec  : 小数部桁数
'*  戻り値      : 率のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
End Function

Function afConvertTextForJavaScript(ByVal vstrText)
'************************************************************************
'*  関数名      : Function afConvertTextForJavaScript()
'*  機能概要    : 改行が入りうる文字列の変換処理
'*  引数        : ByVal vstrText  : 文字列
'*  戻り値      : 変換済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	afConvertTextForJavaScript = Replace(vstrText, vbCrLf, "\r\n")
End Function

Function afConvertTextForHtml(ByVal vstrText)
'************************************************************************
'*  関数名      : Function afConvertTextForHtml()
'*  機能概要    : 改行が入りうる文字列の変換処理
'*  引数        : ByVal vstrText  : 文字列
'*  戻り値      : 変換済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	afConvertTextForHtml = Replace(Replace(cfHtmlEncode(vstrText), vbCrLf, "<br>"), vbLf, "<br>")
End Function

Function afCulculateTankaTekiyou(ByVal vcurBaseKingaku, ByVal vcurValue, ByVal vintTankaTekiyouKubun)
'************************************************************************
'*  関数名      : Function afCulculateTankaTekiyou()
'*  機能概要    : 金額計算処理
'*  引数        : ByVal vcurBaseKingaku       : 基準金額
'*              : ByVal vcurValue             : 指定値
'*              : ByVal vintTankaTekiyouKubun : 単価適用区分
'*  戻り値      : 計算結果金額
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintTankaTekiyouKubun
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE
		afCulculateTankaTekiyou = vcurBaseKingaku * (100 + vcurValue) / 100
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU
		afCulculateTankaTekiyou = vcurBaseKingaku + vcurValue
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		afCulculateTankaTekiyou = vcurValue
	End Select
End Function


'******
'*----- 名称変換の関数群（DBアクセスなし）
'******

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function

Function afGetHanseihinKubunName(ByVal vintHanseihinKubun)
'************************************************************************
'*  関数名      : Function afGetHanseihinKubunName()
'*  機能概要    : 半製品区分の名称を返却する
'*  引数        : ByVal vintHanseihinKubun : 半製品区分
'*  戻り値      : 半製品区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintHanseihinKubun
	Case P_CON_HANSEIHIN_KUBUN_SHOKUZAI
		afGetHanseihinKubunName = "食材"
	Case P_CON_HANSEIHIN_KUBUN_HANSEIHIN
		afGetHanseihinKubunName = "半製品"
	End Select
End Function

Function afGetShiireKubunName(ByVal vintShiireKubun)
'************************************************************************
'*  関数名      : Function afGetShiireKubunName()
'*  機能概要    : 仕入区分の名称を返却する
'*  引数        : ByVal vintShiireKubun : 仕入区分
'*  戻り値      : 仕入区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintShiireKubun
	Case P_CON_SHIIRE_KUBUN_SHIIRE
		afGetShiireKubunName = "仕入"
	Case P_CON_SHIIRE_KUBUN_HONBU_SHUKKO
		afGetShiireKubunName = "本部出庫"
	End Select
End Function

Function afGetKeihiKubunName(ByVal vintKeihiKubun)
'************************************************************************
'*  関数名      : Function afGetKeihiKubunName()
'*  機能概要    : 経費区分の名称を返却する
'*  引数        : ByVal vintKeihiKubun : 経費区分
'*  戻り値      : 経費区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintKeihiKubun
	Case P_CON_KEIHI_KUBUN_SHIIRE
		afGetKeihiKubunName = "仕入"
	Case P_CON_KEIHI_KUBUN_SHOUMOUHIN
		afGetKeihiKubunName = "消耗品"
	End Select
End Function

Function afGetShohinInfoKanriKubunName(ByVal vintShohinInfoKanriKubun)
'************************************************************************
'*  関数名      : Function afGetShohinInfoKanriKubunName()
'*  機能概要    : 商品情報管理区分の名称を返却する
'*  引数        : ByVal vintShohinInfoKanriKubun : 商品情報管理区分
'*  戻り値      : 商品情報管理区分の名称
'*  備考        : 
'*  更新履歴    : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
	Select Case vintShohinInfoKanriKubun
	Case P_CON_SHOHININFO_KANRI_KUBUN_COVERED
		afGetShohinInfoKanriKubunName = "対象"
	Case P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED
		afGetShohinInfoKanriKubunName = "対象外"
	End Select
End Function

Function afGetShohinKubunName(ByVal vintShohinKubun)
'************************************************************************
'*  関数名      : Function afGetShohinKubunName()
'*  機能概要    : 商品区分（PB/NB区分）の名称を返却する
'*  引数        : ByVal vintShohinKubun : 商品区分（PB/NB区分）
'*  戻り値      : 商品区分（PB/NB区分）の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintShohinKubun
	Case P_CON_SHOHIN_KUBUN_NB
		afGetShohinKubunName = "NB商品"
	Case P_CON_SHOHIN_KUBUN_PB
		afGetShohinKubunName = "PB商品"
	End Select
End Function

Function afGetLossKanriTaishoKubunName(ByVal vintLossKanriTaishoKubun)
'************************************************************************
'*  関数名      : Function afGetLossKanriTaishoKubunName()
'*  機能概要    : ロス管理対象区分の名称を返却する
'*  引数        : ByVal vintLossKanriTaishoKubun : ロス管理対象区分
'*  戻り値      : ロス管理対象区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintLossKanriTaishoKubun
	Case P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED
		afGetLossKanriTaishoKubunName = "対象外"
	Case P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI
		afGetLossKanriTaishoKubunName = "対象(棚ロス、廃棄ロス)"
	Case P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY
		afGetLossKanriTaishoKubunName = "対象(廃棄ロスのみ)"
	End Select
End Function

Function afGetKowakeTaishoKubunName(ByVal vintKowakeTaishoKubun)
'************************************************************************
'*  関数名      : Function afGetLossKanriTaishoKubunName()
'*  機能概要    : 小分け対象区分の名称を返却する
'*  引数        : ByVal vintLossKanriTaishoKubun : 小分け対象区分
'*  戻り値      : 小分け対象区分の名称
'*  備考        : 
'*  更新履歴    : Rev 18.7.11 No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Select Case vintKowakeTaishoKubun
	Case P_CON_KOWAKE_TAISHO_KUBUN_COVERED
		afGetKowakeTaishoKubunName = "対象"
	Case P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED
		afGetKowakeTaishoKubunName = "対象外"
	End Select
End Function

Function afGetTenpoTankaTekiyouKubunName(ByVal vintTenpoTankaTekiyouKubun)
'************************************************************************
'*  関数名      : Function afGetTenpoTankaTekiyouKubunName()
'*  機能概要    : 店舗単価適用区分の名称を返却する
'*  引数        : ByVal vintTenpoTankaTekiyouKubun : 店舗単価適用区分
'*  戻り値      : 店舗単価適用区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintTenpoTankaTekiyouKubun
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE
		afGetTenpoTankaTekiyouKubunName = "UP率(％)"
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU
		afGetTenpoTankaTekiyouKubunName = "UP金額"
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		afGetTenpoTankaTekiyouKubunName = "固定金額"
	End Select
End Function


Function afGetDecimalHacchuName(ByVal vintDecimalHacchu)
'************************************************************************
'*  関数名      : Function afGetDecimalHacchuName()
'*  機能概要    : 小数発注フラグの名称を返却する
'*  引数        : ByVal vintDecimalHacchu : 小数発注フラグ
'*  戻り値      : 小数発注フラグの名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintDecimalHacchu
	Case P_CON_DECIMAL_HACCHU_FALSE
		afGetDecimalHacchuName = "しない"
	Case P_CON_DECIMAL_HACCHU_TRUE
		afGetDecimalHacchuName = "する"
	End Select
End Function

Function afGetTaxKubunName(ByVal vintTaxKubun)
'************************************************************************
'*  関数名      : Function afGetTaxKubunName()
'*  機能概要    : 消費税区分の名称を返却する
'*  引数        : ByVal vintTaxKubun : 消費税区分
'*  戻り値      : 消費税区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintTaxKubun
	Case P_CON_TAX_KUBUN_SOTOZEI
		afGetTaxKubunName = "外税"
	Case P_CON_TAX_KUBUN_UCHIZEI
		afGetTaxKubunName = "内税"
	Case P_CON_TAX_KUBUN_HIKAZEI
		afGetTaxKubunName = "非課税"
	End Select
End Function

Function afGetHacchuKubunName(ByVal vintHacchuKubun)
'************************************************************************
'*  関数名      : Function afGetHacchuKubunName()
'*  機能概要    : 発注区分の名称を返却する
'*  引数        : ByVal vintHacchuKubun : 発注区分
'*  戻り値      : 発注区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintHacchuKubun
	Case P_CON_HACCHU_KUBUN_NORMAL
		afGetHacchuKubunName = "通常"
	Case P_CON_HACCHU_KUBUN_SECONDARY_ORDER
		afGetHacchuKubunName = "二次店発注"
	End Select
End Function

Function afGetButsuryuKubunName(ByVal vintButsuryuKubun)
'************************************************************************
'*  関数名      : Function afGetButsuryuKubunName()
'*  機能概要    : 物流区分の名称を返却する
'*  引数        : ByVal vintButsuryuKubun : 物流区分
'*  戻り値      : 物流区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintButsuryuKubun
	Case P_CON_BUTSURYU_CHOKUSOU
		afGetButsuryuKubunName = "直送"
	Case P_CON_BUTSURYU_IKKATSU_BUTSURYU
		afGetButsuryuKubunName = "一括物流"
	Case P_CON_BUTSURYU_KYODOU_HAISOU
		afGetButsuryuKubunName = "共同配送"
	End Select
End Function

Function afGetShokuchiKubunName(ByVal vintShokuchiKubun)
'************************************************************************
'*  関数名      : Function afGetShokuchiKubunName()
'*  機能概要    : 諸口区分の名称を返却する
'*  引数        : ByVal vintShokuchiKubun : 諸口区分
'*  戻り値      : 諸口区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintShokuchiKubun
	Case P_CON_SHOKUCHI_KUBUN_IPPAN
		afGetShokuchiKubunName = "　"
	Case P_CON_SHOKUCHI_KUBUN_SHOKUCHI
		afGetShokuchiKubunName = "諸口"
	End Select
End Function

Function afGetSoubahinKubunName(ByVal vintShokuchiKubun, ByVal vintSoubahinKubun)
'************************************************************************
'*  関数名      : Function afGetSoubahinKubunName()
'*  機能概要    : 相場品区分の名称を返却する
'*  引数        : ByVal vintShokuchiKubun : 諸口区分
'*              : ByVal vintSoubahinKubun : 相場品区分
'*  戻り値      : 相場品区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case vintShokuchiKubun
	Case P_CON_SHOKUCHI_KUBUN_IPPAN
		Select Case vintSoubahinKubun
		Case P_CON_SOUBAHIN_KUBUN_NORMAL
			afGetSoubahinKubunName = "　"
		Case P_CON_SOUBAHIN_KUBUN_SOUBAHIN_NORMAL
			afGetSoubahinKubunName = "相場品(通常)"
		Case P_CON_SOUBAHIN_KUBUN_SOUBAHIN
			afGetSoubahinKubunName = "相場品"
		End Select
	Case P_CON_SHOKUCHI_KUBUN_SHOKUCHI
		afGetSoubahinKubunName = "　"
	End Select
End Function


'******
'*----- クラス
'******

Class RegistRule
'************************************************************************
'*  クラス名    : Class RegistRule
'*  機能概要    : 食材登録ルールマスタデータ格納用クラス
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
	'企業食材CD桁数区分
	Public intKigyoShokuzaiCdKetaKubun
	'企業食材CD桁数
	Public intKigyoShokuzaiCdKetasu
	'企業食材CD頭文字区分
	Public intKigyoShokuzaiCdPrefixKubun
	'企業食材CD頭文字
	Public strKigyoShokuzaiCdPrefix
	'使用コード範囲区分
	Public intCodeRangeKubun
	'使用コード範囲開始
	Public strCodeRangeFrom
	'使用コード範囲終了
	Public strCodeRangeTo
	'自動付番区分
	Public intAutoNumberKubun
	'食材名称登録ルール
	Public strShokuzaiNamingRule
	'新規登録権限区分
	Public intRegistAuthority
	'更新権限区分
	Public intUpdateAuthority
	'企業食材CD入力制御
	Public intKigyoShokuzaiCdInputControl
	'企業食材名称入力制御
	Public intKigyoShokuzaiNameInputControl
	'企業食材ｶﾅ名称入力制御
	Public intKigyoShokuzaiKanaNameInputControl
	'規格入力制御
	Public intKikakuInputControl
	'食材大分類入力制御
	Public intDaibunruiInputControl
	'食材大分類入力制御初期値区分
	Public intDaibunruiInputControlDefaultKubun
	'食材大分類入力制御初期値
	Public intDaibunruiInputControlDefaultValue
	'食材中分類入力制御
	Public intChubunruiInputControl
	'食材中分類入力制御初期値区分
	Public intChubunruiInputControlDefaultKubun
	'食材中分類入力制御初期値
	Public intChubunruiInputControlDefaultValue
	'企業規格委任区分
	Public intKigyoKikakuIninKubun
	'業者食材CD承認通知
	Public intGyoshaShokuzaiCdShoninTsuchi
	'業者食材名称承認通知
	Public intGyoshaShokuzaiNameShoninTsuchi
	'業者食材ｶﾅ名称承認通知
	Public intGyoshaShokuzaiKanaNameShoninTsuchi
	'規格承認通知
	Public intKikakuShoninTsuchi
	'規格ｶﾅ承認通知
	Public intKikakuKanaShoninTsuchi
	'配送ﾊﾟﾀｰﾝ承認通知
	Public intHaisouPatternShoninTsuchi
	'相場品の売価変更承認通知
	Public intSoubahinBaikaChangeShoninTsuchi
	'商品情報管理更新権限区分
	Public intShohinInfoKanriUpdateAuthority
	
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 初期化処理
	'************************************************************************
	Sub Class_Initialize()
		intKigyoShokuzaiCdKetaKubun				= 0
		intKigyoShokuzaiCdKetasu				= 0
		intKigyoShokuzaiCdPrefixKubun			= 0
		strKigyoShokuzaiCdPrefix				= ""
		intCodeRangeKubun						= 0
		strCodeRangeFrom						= ""
		strCodeRangeTo							= ""
		intAutoNumberKubun						= 0
		strShokuzaiNamingRule					= ""
		intRegistAuthority						= 0
		intUpdateAuthority						= 0
		intKigyoShokuzaiCdInputControl			= 0
		intKigyoShokuzaiNameInputControl		= 0
		intKigyoShokuzaiKanaNameInputControl	= 0
		intKikakuInputControl					= 0
		intDaibunruiInputControl				= 0
		intDaibunruiInputControlDefaultKubun	= 0
		intDaibunruiInputControlDefaultValue	= 0
		intChubunruiInputControl				= 0
		intChubunruiInputControlDefaultKubun	= 0
		intChubunruiInputControlDefaultValue	= 0
		intKigyoKikakuIninKubun					= 0
		intGyoshaShokuzaiCdShoninTsuchi			= 0
		intGyoshaShokuzaiNameShoninTsuchi		= 0
		intGyoshaShokuzaiKanaNameShoninTsuchi	= 0
		intKikakuShoninTsuchi					= 0
		intKikakuKanaShoninTsuchi				= 0
		intHaisouPatternShoninTsuchi			= 0
		intSoubahinBaikaChangeShoninTsuchi		= 0
		intShohinInfoKanriUpdateAuthority       = 0
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCdLength
	'*  機能概要    : 企業食材CDの桁数の取得
	'*  引数        : 無し
	'*  戻り値      : CommandTimeout値
	'************************************************************************
	Public Property Get KigyoShokuzaiCdLength()
		If intKigyoShokuzaiCdKetaKubun = 2 Then
			KigyoShokuzaiCdLength = intKigyoShokuzaiCdKetasu
		Else
			KigyoShokuzaiCdLength = 13
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCdPrefix
	'*  機能概要    : 企業食材CDプレフィックスの取得
	'*  引数        : 無し
	'*  戻り値      : CommandTimeout値
	'************************************************************************
	Public Property Get KigyoShokuzaiCdPrefix()
		If intKigyoShokuzaiCdPrefixKubun = 2 Then
			KigyoShokuzaiCdPrefix = strKigyoShokuzaiCdPrefix
		Else
			KigyoShokuzaiCdPrefix = ""
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCdPrefixLength
	'*  機能概要    : 企業食材CDプレフィックスの桁数の取得
	'*  引数        : 無し
	'*  戻り値      : CommandTimeout値
	'************************************************************************
	Public Property Get KigyoShokuzaiCdPrefixLength()
		If intKigyoShokuzaiCdPrefixKubun = 2 Then
			KigyoShokuzaiCdPrefixLength = Len(strKigyoShokuzaiCdPrefix)
		Else
			KigyoShokuzaiCdPrefixLength = 0
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCdSuffixLength
	'*  機能概要    : 企業食材CDサフィックスの桁数の取得
	'*  引数        : 無し
	'*  戻り値      : CommandTimeout値
	'************************************************************************
	Public Property Get KigyoShokuzaiCdSuffixLength()
		Dim xTmp
		If intKigyoShokuzaiCdKetaKubun = 2 Then
			xTmp = intKigyoShokuzaiCdKetasu
		Else
			xTmp = 13
		End If
		If intKigyoShokuzaiCdPrefixKubun = 2 Then
			KigyoShokuzaiCdSuffixLength = xTmp - Len(strKigyoShokuzaiCdPrefix)
		Else
			KigyoShokuzaiCdSuffixLength = xTmp
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCodeFrom
	'*  機能概要    : 企業食材CD(From)の取得
	'*  引数        : 無し
	'*  戻り値      : 企業食材CD(From)
	'************************************************************************
	Public Property Get KigyoShokuzaiCodeFrom()
		If intKigyoShokuzaiCdPrefixKubun = 2 Then
			KigyoShokuzaiCodeFrom = strKigyoShokuzaiCdPrefix & strCodeRangeFrom
		Else
			KigyoShokuzaiCodeFrom = strCodeRangeFrom
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCodeTo
	'*  機能概要    : 企業食材CD(To)の取得
	'*  引数        : 無し
	'*  戻り値      : 企業食材CD(To)
	'************************************************************************
	Public Property Get KigyoShokuzaiCodeTo()
		If intKigyoShokuzaiCdPrefixKubun = 2 Then
			KigyoShokuzaiCodeTo = strKigyoShokuzaiCdPrefix & strCodeRangeTo
		Else
			KigyoShokuzaiCodeTo = strCodeRangeTo
		End If
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get KigyoShokuzaiCodeTo
	'*  機能概要    : 企業食材CD(検索用パターン)の取得
	'*  引数        : 無し
	'*  戻り値      : 企業食材CD(検索用パターン)
	'************************************************************************
	Public Property Get KigyoShokuzaiCodePattern()
		Dim xTmp
		Dim xIdx
		xTmp = strKigyoShokuzaiCdPrefix
		For xIdx = 0 To KigyoShokuzaiCdSuffixLength() - 1
			xTmp = xTmp & "[0-9]"
		Next
		KigyoShokuzaiCodePattern = xTmp
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsCodeRange
	'*  機能概要    : 使用コード範囲指定が有効か無効か
	'*  引数        : 無し
	'*  戻り値      : 使用コード範囲指定する場合True
	'************************************************************************
	Public Property Get IsCodeRange()
		IsCodeRange = (intCodeRangeKubun = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsAutoNumber
	'*  機能概要    : 自動付番するかしない
	'*  引数        : 無し
	'*  戻り値      : 自動付番する場合True
	'************************************************************************
	Public Property Get IsAutoNumber()
		IsAutoNumber = (intAutoNumberKubun = 2 Or intAutoNumberKubun = 3)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsAutoNumberRange
	'*  機能概要    : 自動付番区分が範囲か否か
	'*  引数        : 無し
	'*  戻り値      : 自動付番区分が範囲の場合True
	'************************************************************************
	Public Property Get IsAutoNumberRange()
		IsAutoNumberRange = (intAutoNumberKubun = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsAutoNumberGyoshaShokuzaiCd
	'*  機能概要    : 自動付番区分が「頭文字 + 業者食材コード」か否か
	'*  引数        : 無し
	'*  戻り値      : 自動付番区分が「頭文字 + 業者食材コード」の場合True
	'************************************************************************
	Public Property Get IsAutoNumberGyoshaShokuzaiCd()
		IsAutoNumberGyoshaShokuzaiCd = (intAutoNumberKubun = 3)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsRegistShiiresakiOnly
	'*  機能概要    : 新規登録が仕入先のみか否か
	'*  引数        : 無し
	'*  戻り値      : 新規登録が仕入先のみの場合True
	'************************************************************************
	Public Property Get IsRegistShiiresakiOnly()
		IsRegistShiiresakiOnly = (intRegistAuthority = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsUpdateShiiresakiOnly
	'*  機能概要    : 更新が仕入先のみか否か
	'*  引数        : 無し
	'*  戻り値      : 更新が仕入先のみの場合True
	'************************************************************************
	Public Property Get IsUpdateShiiresakiOnly()
		IsUpdateShiiresakiOnly = (intUpdateAuthority = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsShohinInfoKanriUpdateShiiresakiOnly
	'*  機能概要    : 商品情報管理区分の更新権限が仕入先のみか否か
	'*  引数        : 無し
	'*  戻り値      : 更新が仕入先のみの場合True
	'************************************************************************
	Public Property Get IsShohinInfoKanriUpdateShiiresakiOnly()
		IsShohinInfoKanriUpdateShiiresakiOnly = (intShohinInfoKanriUpdateAuthority = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsKigyoKikakuInin
	'*  機能概要    : 企業規格委任されているか否か
	'*  引数        : 無し
	'*  戻り値      : 企業規格委任されている場合True
	'************************************************************************
	Public Property Get IsKigyoKikakuInin()
		IsKigyoKikakuInin = (intKigyoKikakuIninKubun = 2)
	End Property
End Class
%>
