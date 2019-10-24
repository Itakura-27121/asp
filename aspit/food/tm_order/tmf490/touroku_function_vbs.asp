<!-- touroku_function_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : touroku_function_vbs.asp
'*  機能概要    : 業者食材マスタで使用する関数
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川  
'*              : Rev 15.2.23   存在しない大分類を指定された場合を検出 by 鈴木 
'*  			: Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
'************************************************************************

Sub asInitializeParametersByHid()
'************************************************************************
'*  関数名      : Sub asInitializeParametersByHid
'*  機能概要    : Request("hidXxxxx")からのモジュール変数初期化処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.04.24  食材却下 by 樋野
'*  　　　　    : Rev 14.06.10  項目「温度帯」追加 by 江崎
'*              : Rev 14.7.9    企業による食材削除ﾌﾗｸﾞ追加 by 森川
'*  		    : Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
    Dim xstrNewRejectReason				'コメント 改行のみ時用

	Call csOutputLogDebug("asInitializeParametersByHid(function_vbs.asp)", "", apblnConst_DebugMode)
	apstrKigyoShokuzaiCd				 = cfRequestToCStr("hidKigyoShokuzaiCd")
	apstrKigyoShokuzaiCd_Before			 = cfRequestToCStr("hidKigyoShokuzaiCd_Before")
	'apstrRejectReason                    = cfRequestToCStr("hidRejectReason")
	xstrNewRejectReason                  = cfRequestToCStr("hidRejectReason")
	apstrRejectReason                    = afNewLineCharDel(xstrNewRejectReason)
	
	apstrOldKigyoShokuzaiName			 = cfRequestToCStr("hidOldKigyoShokuzaiName")
	apstrKigyoShokuzaiName				 = cfRequestToCStr("hidKigyoShokuzaiName")
	apstrOldKigyoShokuzaiKanaName		 = cfRequestToCStr("hidOldKigyoShokuzaiKanaName")
	apstrKigyoShokuzaiKanaName			 = cfRequestToCStr("hidKigyoShokuzaiKanaName")

	apstrUsableDateFrom					 = cfRequestToCStr("hidUsableDateFrom")
	apstrUsableDateTo					 = cfRequestToCStr("hidUsableDateTo")
	apintDaiBunruiCd					 = cfRequestToCLng("hidDaiBunruiCd", 0)
	apintChuBunruiCd					 = cfRequestToCLng("hidChuBunruiCd", 0)

	aplngKigyoCd					     = cfRequestToCLng("hidKigyoCd", 0)
	apstrGyoshaShokuzaiCd				 = cfRequestToCStr("hidGyoshaShokuzaiCd")
	apstrGyoshaShokuzaiName				 = cfRequestToCStr("hidGyoshaShokuzaiName")
	apstrGyoshaShokuzaiKanaName			 = cfRequestToCStr("hidGyoshaShokuzaiKanaName")
	apstrKikakuName						 = cfRequestToCStr("hidKikakuName")
	apstrKikakuKanaName					 = cfRequestToCStr("hidKikakuKanaName")
	'--配送パターン現在設定
	apintOldHaisouPatternCd				 = cfRequestToCLng("hidOldHaisouPatternCd", 0)
	apstrOldOptionalHaisouPattern		 = cfRequestToCStr("hidOldOptionalHaisouPattern")
	'--配送パターン変更後設定
	apintHaisouPatternCd				 = cfRequestToCLng("hidHaisouPatternCd", 0)
	apstrOptionalHaisouPattern			 = cfRequestToCStr("hidOptionalHaisouPattern")
	
	apintTemperatureZone    			 = cfRequestToCLng("hidTemperatureZone", 0)
	
	apintShohinInfoManageKubun           = cfRequestToCLng("hidShohinInfoManageKubun", P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE)
    apintRelatedShohinInfoKubun          = cfRequestToCLng("hidRelatedShohinInfoKubun", P_CON_RELATED_SHOHIN_INFO_ALL)
    
    
    '--商品情報関連
    apstrShohinInfo_ShohinNmLong         = cfRequestToCStr("hidShohinName")
    apstrShohinInfo_MakerCd              = cfRequestToCStr("hidMakerCd")
    apstrShohinInfo_MakerPrvCd           = cfRequestToCStr("hidMakerPCd")
    apstrShohinInfo_CmGoodsCd            = cfRequestToCStr("hidCoShohin")
    apstrShohinInfo_FDBFlg               = cfRequestToCStr("hidFDBFLG")
    apstrITFCd                           = cfNullToDefault(cfRequestToCStr("hidITFCode"),"0")
    apstrShohinInfo_DefaultShohinNmLong  = cfRequestToCStr("hidShohinInfo_DefaultShohinName") 
    
    '一覧から遷移時の商品関連付け企業コード
    apstrShohinInfo_KigyoCd              = cfRequestToCStr("hidShohinInfo_KigyoCd")
	
	apblnModifyData						 = (cfRequestToCLng("hidModifyData", 0) = 1)
	apintTankaTani						 = cfRequestToCLng("hidTankaTani", 0)
	apintDecimalHacchu					 = cfRequestToCLng("hidDecimalHacchu", P_CON_DECIMAL_HACCHU_TRUE)
	apintTaxKubun						 = cfRequestToCLng("hidTaxKubun", P_CON_TAX_KUBUN_SOTOZEI)
	apintHacchuKubun					 = cfRequestToCLng("hidHacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
	apintButsuryuKubun					 = cfRequestToCLng("hidButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
	apintShokuchiKubun					 = cfRequestToCLng("hidShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
	apintSoubahinKubun					 = cfRequestToCLng("hidSoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
    apintShoninKubun                     = cfRequestToCLng("hidShoninKubun", P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI)
    apblnDeletedShokuzai				 = (cfRequestToCLng("hidDeletedShokuzai", 0) = 1)
	apintGyoshaIninFlg					 = cfRequestToCLng("hidGyoshaIninFlg", 0)

	
'	apstrCurrent_KigyoShokuzaiName		 = cfRequestToCStr("hidCurrent_KigyoShokuzaiName")
'	apstrCurrent_KigyoShokuzaiKanaName	 = cfRequestToCStr("hidCurrent_KigyoShokuzaiKanaName")
	apstrCurrent_UsableDateFrom			 = cfRequestToCStr("hidCurrent_UsableDateFrom")
	apstrCurrent_UsableDateTo			 = cfRequestToCStr("hidCurrent_UsableDateTo")
'	apintCurrent_DaiBunruiCd			 = cfRequestToCLng("hidCurrent_DaiBunruiCd", 0)
'	apintCurrent_ChuBunruiCd			 = cfRequestToCLng("hidCurrent_ChuBunruiCd", 0)
	apintCurrent_TankaTani				 = cfRequestToCLng("hidCurrent_TankaTani", 0)
	apintCurrent_DecimalHacchu			 = cfRequestToCLng("hidCurrent_DecimalHacchu", P_CON_DECIMAL_HACCHU_TRUE)
	apintCurrent_TaxKubun				 = cfRequestToCLng("hidCurrent_TaxKubun", P_CON_TAX_KUBUN_SOTOZEI)
	apintCurrent_HacchuKubun			 = cfRequestToCLng("hidCurrent_HacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
	apintCurrent_ButsuryuKubun			 = cfRequestToCLng("hidCurrent_ButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
	apintCurrent_ShokuchiKubun			 = cfRequestToCLng("hidCurrent_ShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
'	apintCurrent_SoubahinKubun			 = cfRequestToCLng("hidCurrent_SoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
	
	apblnReflectTanka					 = (cfRequestToCLng("hidReflectTanka", 0) = 1)
	apcurOldHonbuBaika					 = cfRequestToCCur("hidOldHonbuBaika", 0)
	apcurOldTenpoBaika					 = cfRequestToCCur("hidOldTenpoBaika", 0)
	apintOldTenpoTankaTekiyouKubun		 = cfRequestToCLng("hidOldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apstrNewTankaBeginDate				 = cfRequestToCStr("hidNewTankaBeginDate")
	apcurNewHonbuBaika					 = cfRequestToCCur("hidNewHonbuBaika", 0)
	apcurNewTenpoBaika					 = cfRequestToCCur("hidNewTenpoBaika", 0)
	apintNewTenpoTankaTekiyouKubun		 = cfRequestToCLng("hidNewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apstrNewTankaBeginDate_Before		 = cfRequestToCStr("hidNewTankaBeginDate_Before")
	apcurOldHonbuBaika_Before            = cfRequestToCCur("hidOldHonbuBaika_Before", 0)
	apcurOldTenpoBaikaResult_Before      = cfRequestToCCur("hidOldTenpoBaika_Before", 0)
	apcurNewHonbuBaika_Beofre            = cfRequestToCCur("hidNewHonbuBaika_Before", 0)
	apcurNewTenpoBaikaResult_Before      = cfRequestToCCur("hidNewTenpoBaika_Before", 0)
	
	apintHacchuTani						 = cfRequestToCLng("hidHacchuTani", 0)
	apcurHacchuIrisu					 = cfRequestToCCur("hidHacchuIrisu", 1)
	apstrShokuzaiBikou					 = cfRequestToCStr("hidShokuzaiBikou")
	apcurPrevOldHonbuBaika				 = cfRequestToCCur("hidPrevOldHonbuBaika", 0)
	apcurPrevOldTenpoBaika				 = cfRequestToCCur("hidPrevOldTenpoBaika", 0)
	apstrPrevNewTankaBeginDate			 = cfRequestToCStr("hidPrevNewTankaBeginDate")
	apcurPrevNewHonbuBaika				 = cfRequestToCCur("hidPrevNewHonbuBaika", 0)
	apcurPrevNewTenpoBaika				 = cfRequestToCCur("hidPrevNewTenpoBaika", 0)
	
	apblnEnableTanka_2					 = (cfRequestToCLng("hidEnableTanka_2", 0) = 1)
	apblnReflectTanka_2					 = (cfRequestToCLng("hidReflectTanka_2", 0) = 1)
	apcurOldHonbuBaika_2				 = cfRequestToCCur("hidOldHonbuBaika_2", 0)
	apcurOldTenpoBaika_2				 = cfRequestToCCur("hidOldTenpoBaika_2", 0)
	apintOldTenpoTankaTekiyouKubun_2	 = cfRequestToCLng("hidOldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurNewHonbuBaika_2				 = cfRequestToCCur("hidNewHonbuBaika_2", 0)
	apcurNewTenpoBaika_2				 = cfRequestToCCur("hidNewTenpoBaika_2", 0)
	apintNewTenpoTankaTekiyouKubun_2	 = cfRequestToCLng("hidNewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurOldHonbuBaika_2_Before          = cfRequestToCCur("hidOldHonbuBaika_2_Before", 0)
	apcurOldTenpoBaikaResult_2_Before    = cfRequestToCCur("hidOldTenpoBaika_2_Before", 0)
	apcurNewHonbuBaika_2_Beofre          = cfRequestToCCur("hidNewHonbuBaika_2_Before", 0)
	apcurNewTenpoBaikaResult_2_Before    = cfRequestToCCur("hidNewTenpoBaika_2_Before", 0)
	
	apintHacchuTani_2					 = cfRequestToCLng("hidHacchuTani_2", 0)
	apcurHacchuIrisu_2					 = cfRequestToCCur("hidHacchuIrisu_2", 1)
	apstrShokuzaiBikou_2				 = cfRequestToCStr("hidShokuzaiBikou_2")
	apcurPrevOldHonbuBaika_2			 = cfRequestToCCur("hidPrevOldHonbuBaika_2", 0)
	apcurPrevOldTenpoBaika_2			 = cfRequestToCCur("hidPrevOldTenpoBaika_2", 0)
	apcurPrevNewHonbuBaika_2			 = cfRequestToCCur("hidPrevNewHonbuBaika_2", 0)
	apcurPrevNewTenpoBaika_2			 = cfRequestToCCur("hidPrevNewTenpoBaika_2", 0)
	
	apblnEnableTanka_3					 = (cfRequestToCLng("hidEnableTanka_3", 0) = 1)
	apblnReflectTanka_3					 = (cfRequestToCLng("hidReflectTanka_3", 0) = 1)
	apcurOldHonbuBaika_3				 = cfRequestToCCur("hidOldHonbuBaika_3", 0)
	apcurOldTenpoBaika_3				 = cfRequestToCCur("hidOldTenpoBaika_3", 0)
	apintOldTenpoTankaTekiyouKubun_3	 = cfRequestToCLng("hidOldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurNewHonbuBaika_3				 = cfRequestToCCur("hidNewHonbuBaika_3", 0)
	apcurNewTenpoBaika_3				 = cfRequestToCCur("hidNewTenpoBaika_3", 0)
	apintNewTenpoTankaTekiyouKubun_3	 = cfRequestToCLng("hidNewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurOldHonbuBaika_3_Before          = cfRequestToCCur("hidOldHonbuBaika_3_Before", 0)
	apcurOldTenpoBaikaResult_3_Before    = cfRequestToCCur("hidOldTenpoBaika_3_Before", 0)
	apcurNewHonbuBaika_3_Beofre          = cfRequestToCCur("hidNewHonbuBaika_3_Before", 0)
	apcurNewTenpoBaikaResult_3_Before    = cfRequestToCCur("hidNewTenpoBaika_3_Before", 0)
	
	apintHacchuTani_3					 = cfRequestToCLng("hidHacchuTani_3", 0)
	apcurHacchuIrisu_3					 = cfRequestToCCur("hidHacchuIrisu_3", 1)
	apstrShokuzaiBikou_3				 = cfRequestToCStr("hidShokuzaiBikou_3")
	apcurPrevOldHonbuBaika_3			 = cfRequestToCCur("hidPrevOldHonbuBaika_3", 0)
	apcurPrevOldTenpoBaika_3			 = cfRequestToCCur("hidPrevOldTenpoBaika_3", 0)
	apcurPrevNewHonbuBaika_3			 = cfRequestToCCur("hidPrevNewHonbuBaika_3", 0)
	apcurPrevNewTenpoBaika_3			 = cfRequestToCCur("hidPrevNewTenpoBaika_3", 0)
	
	apcurCurrent_OldHonbuBaika					 = cfRequestToCCur("hidCurrent_OldHonbuBaika", 0)
	apcurCurrent_OldTenpoBaika					 = cfRequestToCCur("hidCurrent_OldTenpoBaika", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun		 = cfRequestToCLng("hidCurrent_OldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apstrCurrent_NewTankaBeginDate				 = cfRequestToCStr("hidCurrent_NewTankaBeginDate")
	apcurCurrent_NewHonbuBaika					 = cfRequestToCCur("hidCurrent_NewHonbuBaika", 0)
	apcurCurrent_NewTenpoBaika					 = cfRequestToCCur("hidCurrent_NewTenpoBaika", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun		 = cfRequestToCLng("hidCurrent_NewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani						 = cfRequestToCLng("hidCurrent_HacchuTani", 0)
	apcurCurrent_HacchuIrisu					 = cfRequestToCCur("hidCurrent_HacchuIrisu", 1)
	apstrCurrent_ShokuzaiBikou					 = cfRequestToCStr("hidCurrent_ShokuzaiBikou")

	apcurCurrent_PrevOldHonbuBaika				 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika", 0)
	apcurCurrent_PrevOldTenpoBaika				 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika", 0)
	apstrCurrent_PrevNewTankaBeginDate			 = cfRequestToCStr("hidCurrent_PrevNewTankaBeginDate")
	apcurCurrent_PrevNewHonbuBaika				 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika", 0)
	apcurCurrent_PrevNewTenpoBaika				 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika", 0)
	
	apcurCurrent_OldHonbuBaika_2				 = cfRequestToCCur("hidCurrent_OldHonbuBaika_2", 0)
	apcurCurrent_OldTenpoBaika_2				 = cfRequestToCCur("hidCurrent_OldTenpoBaika_2", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun_2	 = cfRequestToCLng("hidCurrent_OldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurCurrent_NewHonbuBaika_2				 = cfRequestToCCur("hidCurrent_NewHonbuBaika_2", 0)
	apcurCurrent_NewTenpoBaika_2				 = cfRequestToCCur("hidCurrent_NewTenpoBaika_2", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun_2	 = cfRequestToCLng("hidCurrent_NewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani_2					 = cfRequestToCLng("hidCurrent_HacchuTani_2", 0)
	apcurCurrent_HacchuIrisu_2					 = cfRequestToCCur("hidCurrent_HacchuIrisu_2", 1)
	apstrCurrent_ShokuzaiBikou_2				 = cfRequestToCStr("hidCurrent_ShokuzaiBikou_2")

	apcurCurrent_PrevOldHonbuBaika_2			 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika_2", 0)
	apcurCurrent_PrevOldTenpoBaika_2			 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika_2", 0)
	apcurCurrent_PrevNewHonbuBaika_2			 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika_2", 0)
	apcurCurrent_PrevNewTenpoBaika_2			 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika_2", 0)
	
	apcurCurrent_OldHonbuBaika_3				 = cfRequestToCCur("hidCurrent_OldHonbuBaika_3", 0)
	apcurCurrent_OldTenpoBaika_3				 = cfRequestToCCur("hidCurrent_OldTenpoBaika_3", 0)
	apintCurrent_OldTenpoTankaTekiyouKubun_3	 = cfRequestToCLng("hidCurrent_OldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apcurCurrent_NewHonbuBaika_3				 = cfRequestToCCur("hidCurrent_NewHonbuBaika_3", 0)
	apcurCurrent_NewTenpoBaika_3				 = cfRequestToCCur("hidCurrent_NewTenpoBaika_3", 0)
	apintCurrent_NewTenpoTankaTekiyouKubun_3	 = cfRequestToCLng("hidCurrent_NewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	apintCurrent_HacchuTani_3					 = cfRequestToCLng("hidCurrent_HacchuTani_3", 0)
	apcurCurrent_HacchuIrisu_3					 = cfRequestToCCur("hidCurrent_HacchuIrisu_3", 1)
	apstrCurrent_ShokuzaiBikou_3				 = cfRequestToCStr("hidCurrent_ShokuzaiBikou_3")

	apcurCurrent_PrevOldHonbuBaika_3			 = cfRequestToCCur("hidCurrent_PrevOldHonbuBaika_3", 0)
	apcurCurrent_PrevOldTenpoBaika_3			 = cfRequestToCCur("hidCurrent_PrevOldTenpoBaika_3", 0)
	apcurCurrent_PrevNewHonbuBaika_3			 = cfRequestToCCur("hidCurrent_PrevNewHonbuBaika_3", 0)
	apcurCurrent_PrevNewTenpoBaika_3			 = cfRequestToCCur("hidCurrent_PrevNewTenpoBaika_3", 0)

		
End Sub

Function afNewLineCharDel(vName)
'************************************************************************
'*  関数名      : Function afNewLineCharDel
'*  機能概要    : 改行削除
'*  引数        : 文字列
'*  戻り値      : 改行コード除去文字        
'*  備考        :
'*  更新履歴    : Rev 14.04.24  新規作成 by 樋野
'************************************************************************
    Dim xstrNewRejectReason				'コメント 改行のみ時用
    Dim xstrNewLineCharDel				'コメント 改行のみ時用

	xstrNewRejectReason                  = vName
	xstrNewLineCharDel                   = Replace(xstrNewRejectReason, vbCrLf, "")
	if xstrNewLineCharDel = xstrNewRejectReason then
	    xstrNewLineCharDel =  Replace(xstrNewRejectReason, vbCr, "")
	end if
	if xstrNewLineCharDel = xstrNewRejectReason then
	    xstrNewLineCharDel =  Replace(xstrNewRejectReason, vbLf, "")
	end if
	if Trim(xstrNewLineCharDel) = "" then
	    xstrNewLineCharDel	= ""
	end if
	afNewLineCharDel                    = xstrNewLineCharDel
End Function

Function afGetGyoshaShokuzaiData(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData
'*  機能概要    : 業者食材データの取得処理(基本情報)
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  　　　　    : Rev 14.06.10  項目「温度帯」追加 by 江崎
'*              : Rev 14.7.9 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetGyoshaShokuzaiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	
	xSql = xSql & " [M_業者企業食材].[業者食材CD] AS 業者食材CD"
	xSql = xSql & ",[M_業者企業食材].[企業CD] AS 企業CD"
	xSql = xSql & ",[M_企業].[企業略称] AS 企業略称"
	xSql = xSql & ",[M_業者企業食材].[企業食材CD] AS 企業食材CD"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] AS 業者企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[業者食材ｶﾅ名称] AS 業者食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[企業食材名称] AS 企業食材名称"
	xSql = xSql & ",[M_業者企業食材].[企業食材ｶﾅ名称] AS 企業食材ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[規格] AS 規格"
	xSql = xSql & ",[M_業者企業食材].[規格ｶﾅ名称] AS 規格ｶﾅ名称"
	xSql = xSql & ",[M_業者企業食材].[取扱開始日] AS 取扱開始日"    
	xSql = xSql & ",[M_業者企業食材].[取扱終了日] AS 取扱終了日"    
	'--業者単価関連項目
	xSql = xSql & ",[M_業者企業食材].[業者新単価開始日] AS 業者新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者本部旧売価] AS 業者本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者本部新売価] AS 業者本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧売価] AS 業者店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新売価] AS 業者店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者店舗旧単価適用区分] AS 業者店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者店舗新単価適用区分] AS 業者店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[業者前回新単価開始日] AS 業者前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部旧売価] AS 業者前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回本部新売価] AS 業者前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗旧売価] AS 業者前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[業者前回店舗新売価] AS 業者前回店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[業者発注入数] AS 業者発注入数"
	xSql = xSql & ",[M_業者企業食材].[業者発注単位] AS 業者発注単位"
	'--企業単価関連項目
	xSql = xSql & ",[M_業者企業食材].[新単価開始日] AS 企業新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[本部旧売価] AS 企業本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[本部新売価] AS 企業本部新売価"
	xSql = xSql & ",[M_業者企業食材].[店舗旧売価] AS 企業店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[店舗新売価] AS 企業店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[店舗旧単価適用区分] AS 企業店舗旧単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[店舗新単価適用区分] AS 企業店舗新単価適用区分"
	xSql = xSql & ",[M_業者企業食材].[前回新単価開始日] AS 企業前回新単価開始日"
	xSql = xSql & ",[M_業者企業食材].[前回本部旧売価] AS 企業前回本部旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回本部新売価] AS 企業前回本部新売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗旧売価] AS 企業前回店舗旧売価"
	xSql = xSql & ",[M_業者企業食材].[前回店舗新売価] AS 企業前回店舗新売価"
	xSql = xSql & ",[M_業者企業食材].[発注入数] AS 企業発注入数"
	xSql = xSql & ",[M_業者企業食材].[発注単位] AS 企業発注単位"
	'--業者その他項目
	xSql = xSql & ",[M_業者企業食材].[業者単価単位] AS 単価単位"
	xSql = xSql & ",[M_業者企業食材].[業者消費税区分] AS 消費税区分"
	xSql = xSql & ",[M_業者企業食材].[業者発注区分] AS 発注区分"
	xSql = xSql & ",[M_業者企業食材].[業者物流区分] AS 物流区分"
	xSql = xSql & ",[M_業者企業食材].[大分類CD] AS 大分類コード"
	xSql = xSql & ",[M_業者企業食材].[中分類CD] AS 中分類コード"
	xSql = xSql & ",[M_業者企業食材].[登録日付] AS 登録日付"
	xSql = xSql & ",[M_業者企業食材].[修正日付] AS 修正日付"
	xSql = xSql & ",[M_業者企業食材].[企業反映日付] AS 企業反映日付"	
	xSql = xSql & ",[M_業者企業食材].[諸口区分] AS 諸口区分"
	xSql = xSql & ",[M_業者企業食材].[業者相場品区分] AS 相場品区分"
	xSql = xSql & ",[M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",[M_業者企業食材].[商品情報管理区分] AS 商品情報管理区分"
	xSql = xSql & ",[M_業者企業食材].[業者取扱開始日] AS 業者取扱開始日"    
	xSql = xSql & ",[M_業者企業食材].[業者取扱終了日] AS 業者取扱終了日"
	xSql = xSql & ",[M_業者企業食材].[小数発注] AS 小数発注"
	xSql = xSql & ",[M_業者企業食材].[業者小数発注] AS 業者小数発注"
    xSql = xSql & ",[M_業者企業食材].[備考] AS 備考"
	xSql = xSql & ",[M_業者企業食材].[業者備考] AS 業者備考"
	xSql = xSql & ",[M_業者企業食材].[温度帯] AS 温度帯"
	'承認区分の取得
	xSql = xSql & ",CASE WHEN 承認履歴.[ステータス] IS NULL "
'    xSql = xSql & "   THEN   CASE WHEN ([M_業者企業食材].[企業反映日付] < ISNULL([M_業者企業食材].[修正日付],[M_業者企業食材].[登録日付]) "
'    xSql = xSql & "			    OR [M_業者企業食材].[企業反映日付] IS NULL ) "
    xSql = xSql & "   THEN ( CASE WHEN [M_業者企業食材].[企業反映日付] IS NULL "
    xSql = xSql & "			THEN 0 "
    xSql = xSql & "	        WHEN [M_業者企業食材].[企業反映日付] < ISNULL([M_業者企業食材].[修正日付],[M_業者企業食材].[登録日付]) "
    xSql = xSql & "			THEN 1 "
    xSql = xSql & "			ELSE 2 "
    xSql = xSql & "			END) "
'    xSql = xSql & "	ELSE ( CASE WHEN (承認履歴.[ステータス] = 0 OR 承認履歴.[ステータス] = 1) "
'    xSql = xSql & "			THEN 0 "
'    xSql = xSql & "			ELSE 承認履歴.[ステータス] "
'    xSql = xSql & "			END) "
    xSql = xSql & "	ELSE 承認履歴.[ステータス] "
    xSql = xSql & "	END AS 承認区分 "
	
	'▼FDB使用区分 = 1の場合
	If apblnUseFDBKubun = True Then
	    xSql = xSql & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.商品名・長, FDB商品情報.商品名・長),'') AS FDB商品名称 "
	    xSql = xSql & " , ISNULL(M_FDB商品関連.企業CD, 全企業FDB商品関連.企業CD) AS FDB企業CD "
	    xSql = xSql & " , ISNULL(M_FDB商品関連.FDBFLG, 全企業FDB商品関連.FDBFLG) AS FDBFLG "
	    xSql = xSql & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカーコード, FDB商品情報.メーカーコード),'') AS メーカーコード "
	    xSql = xSql & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカープライベートコード, FDB商品情報.メーカープライベートコード),'') AS メーカープライベートコード "
	    xSql = xSql & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.共通商品コード, FDB商品情報.共通商品コード),'') AS 共通商品コード "
	    xSql = xSql & " , ISNULL(M_FDB商品関連.ITFコード, 全企業FDB商品関連.ITFコード) AS ITFコード "   
	End If
		
	xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
	
	xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [M_業者企業食材].[企業CD]"
	
'	xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
'	xSql = xSql & " ON [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
'	xSql = xSql & " AND [M_企業仕入先].[企業CD] = [M_業者企業食材].[企業CD]"
	
	'承認区分取得用Join
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT * FROM M_業者企業食材_承認履歴 "
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_業者企業食材_承認履歴 TMP "
    xSql = xSql & " 	WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & " 	AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時  "
    xSql = xSql & " ) "
	xSql = xSql & " ) AS 承認履歴"
	xSql = xSql & " ON 承認履歴.[食材ID] = [M_業者企業食材].[食材ID]"
	
	'▼FDB使用区分 = 1の場合
	If apblnUseFDBKubun = True Then
	    xSql = xSql & " LEFT JOIN M_FDB商品関連"
	    xSql = xSql & " ON M_業者企業食材.業者食材CD=M_FDB商品関連.業者食材CD"
	    xSql = xSql & " AND M_業者企業食材.業者CD=M_FDB商品関連.業者CD"	
	    xSql = xSql & " AND M_業者企業食材.企業CD=M_FDB商品関連.企業CD"
	    xSql = xSql & " LEFT JOIN M_FDB商品関連 全企業FDB商品関連"
	    xSql = xSql & " ON M_業者企業食材.業者食材CD=全企業FDB商品関連.業者食材CD"	
	    xSql = xSql & " AND M_業者企業食材.業者CD=全企業FDB商品関連.業者CD"	
	    xSql = xSql & " AND 全企業FDB商品関連.企業CD=0 "
	    xSql = xSql & " LEFT JOIN M_FDB商品情報_商品基本他"
	    xSql = xSql & " ON M_FDB商品情報_商品基本他.業者CD= ( CASE WHEN M_FDB商品関連.FDBFLG=1 THEN 0 ELSE M_FDB商品関連.業者CD END )"
	    xSql = xSql & " AND M_FDB商品関連.メーカーコード=M_FDB商品情報_商品基本他.メーカーコード"
	    xSql = xSql & " AND M_FDB商品関連.メーカープライベートコード=M_FDB商品情報_商品基本他.メーカープライベートコード"
	    xSql = xSql & " AND M_FDB商品関連.共通商品コード=M_FDB商品情報_商品基本他.共通商品コード "
	    xSql = xSql & " LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報"
	    xSql = xSql & " ON FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END )"
	    xSql = xSql & " AND 全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード"
	    xSql = xSql & " AND 全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード"
	    xSql = xSql & " AND 全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "    
	End If
	
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_SHOKUZAI_DELETED_DISPLAY
		Set xParameterList = Nothing
		Exit Function
	Case Else
	    
	    apstrGyoshaShokuzaiCd				     =  cfTryCStr(xTempTbl(0,0))
	    aplngKigyoCd                             =  cfTryCLng(xTempTbl(1,0),0)
	    apstrKigyoName                           =  cfTryCStr(xTempTbl(2,0))
	    apstrKigyoShokuzaiCd                     =  cfTryCStr(xTempTbl(3,0))
	    apstrGyoshaShokuzaiName                  =  cfTryCStr(xTempTbl(4,0))
	    apstrGyoshaShokuzaiKanaName              =  cfTryCStr(xTempTbl(5,0))
	    apstrKigyoShokuzaiName                   =  cfTryCStr(xTempTbl(6,0))
	    apstrKigyoShokuzaiKanaName               =  cfTryCStr(xTempTbl(7,0))
	    apstrKikakuName                          =  cfTryCStr(xTempTbl(8,0))
	    apstrKikakuKanaName                      =  cfTryCStr(xTempTbl(9,0))
	    apstrCurrent_UsableDateFrom              =  cfIIf(cfTryCStr(xTempTbl(10,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(10,0)))
	    apstrCurrent_UsableDateTo                =  cfIIf(cfTryCStr(xTempTbl(11,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(11,0)))
	    '--業者単価関連項目
	    apstrNewTankaBeginDate                   =  cfIIf(cfTryCStr(xTempTbl(12,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(12,0)))
	    apcurOldHonbuBaika                       =  cfTryCCur(xTempTbl(13,0),0)
	    apcurNewHonbuBaika                       =  cfTryCCur(xTempTbl(14,0),0)
	    apcurOldTenpoBaika                       =  cfTryCCur(xTempTbl(15,0),0)
	    apcurNewTenpoBaika                       =  cfTryCCur(xTempTbl(16,0),0)
	    apintOldTenpoTankaTekiyouKubun           =  cfTryCLng(xTempTbl(17,0),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	    apintNewTenpoTankaTekiyouKubun           =  cfTryCLng(xTempTbl(18,0),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	    apstrPrevNewTankaBeginDate               =  cfIIf(cfTryCStr(xTempTbl(19,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(19,0)))
	    apcurPrevOldHonbuBaika                   =  cfTryCCur(xTempTbl(20,0),0)
	    apcurPrevNewHonbuBaika                   =  cfTryCCur(xTempTbl(21,0),0)
	    apcurPrevOldTenpoBaika                   =  cfTryCCur(xTempTbl(22,0),0)
	    apcurPrevNewTenpoBaika                   =  cfTryCCur(xTempTbl(23,0),0)
	    apcurHacchuIrisu                         =  cfTryCCur(xTempTbl(24,0),1)
	    apintHacchuTani                          =  cfTryCLng(xTempTbl(25,0),0)
	    '--企業単価関連項目
	    apstrCurrent_NewTankaBeginDate           =  cfIIf(cfTryCStr(xTempTbl(26,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(26,0)))
	    apcurCurrent_OldHonbuBaika               =  cfTryCCur(xTempTbl(27,0),0)
	    apcurCurrent_NewHonbuBaika               =  cfTryCCur(xTempTbl(28,0),0)
	    apcurCurrent_OldTenpoBaika               =  cfTryCCur(xTempTbl(29,0),0)
	    apcurCurrent_NewTenpoBaika               =  cfTryCCur(xTempTbl(30,0),0)
	    apintCurrent_OldTenpoTankaTekiyouKubun   =  cfTryCLng(xTempTbl(31,0),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	    apintCurrent_NewTenpoTankaTekiyouKubun   =  cfTryCLng(xTempTbl(32,0),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
	    apstrCurrent_PrevNewTankaBeginDate       =  cfIIf(cfTryCStr(xTempTbl(33,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(33,0)))
	    apcurCurrent_PrevOldHonbuBaika           =  cfTryCCur(xTempTbl(34,0),0)
	    apcurCurrent_PrevNewHonbuBaika           =  cfTryCCur(xTempTbl(35,0),0)
	    apcurCurrent_PrevOldTenpoBaika           =  cfTryCCur(xTempTbl(36,0),0)
	    apcurCurrent_PrevNewTenpoBaika           =  cfTryCCur(xTempTbl(37,0),0)
	    apcurCurrent_HacchuIrisu                 =  cfTryCCur(xTempTbl(38,0),1)
	    apintCurrent_HacchuTani                  =  cfTryCLng(xTempTbl(39,0),0)
	    '--業者その他項目
	    apintTankaTani                           =  cfTryCLng(xTempTbl(40,0),0)
	    apintTaxKubun                            =  cfTryCLng(xTempTbl(41,0),P_CON_TAX_KUBUN_SOTOZEI)
	    apintHacchuKubun                         =  cfTryCLng(xTempTbl(42,0),P_CON_HACCHU_KUBUN_NORMAL)
	    apintButsuryuKubun                       =  cfTryCLng(xTempTbl(43,0),P_CON_BUTSURYU_CHOKUSOU)
	    apintDaiBunruiCd                         =  cfTryCLng(xTempTbl(44,0),0)
	    apintChuBunruiCd                         =  cfTryCLng(xTempTbl(45,0),0)
	    apstrTourokuDate                         =  cfTryCStr(xTempTbl(46,0))
	    apstrShuuseiDate                         =  cfTryCStr(xTempTbl(47,0))
	    apstrHaneiDate                           =  cfTryCStr(xTempTbl(48,0))
	    apintShokuchiKubun                       =  cfTryCLng(xTempTbl(49,0),P_CON_SHOKUCHI_KUBUN_IPPAN)
	    apintSoubahinKubun                       =  cfTryCLng(xTempTbl(50,0),P_CON_SOUBAHIN_KUBUN_NORMAL)
	    apintHaisouPatternCd                     =  cfTryCLng(xTempTbl(51,0),0)
	    apintShohinInfoManageKubun               =  cfTryCLng(xTempTbl(52,0),P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE)
	    apstrUsableDateFrom                      =  cfIIf(cfTryCStr(xTempTbl(53,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(53,0)))
	    apstrUsableDateTo                        =  cfIIf(cfTryCStr(xTempTbl(54,0)) = "", P_CON_DATE_ALL_9, cfTryCStr(xTempTbl(54,0)))
	    apintCurrent_DecimalHacchu               =  cfTryCLng(xTempTbl(55,0),P_CON_DECIMAL_HACCHU_FALSE)
	    apintDecimalHacchu                       =  cfTryCLng(xTempTbl(56,0),P_CON_DECIMAL_HACCHU_FALSE)
	    apstrCurrent_ShokuzaiBikou				 =  cfTryCStr(xTempTbl(57,0))
	    apstrShokuzaiBikou                       =  cfTryCStr(xTempTbl(58,0))
	    apintTemperatureZone                     =  cfTryCLng(xTempTbl(59,0), P_CON_TEMPERATURE_ZONE_NONE)
	    apintShoninKubun                         =  cfTryCLng(xTempTbl(60,0), P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI)
	    
	    '--FDB商品情報関連項目
	    If apblnUseFDBKubun = True Then
	        apstrShohinInfo_ShohinNmLong         =  cfTryCStr(xTempTbl(61,0))
	        apstrShohinInfo_KigyoCd              =  cfTryCStr(xTempTbl(62,0))
	        apstrShohinInfo_FDBFlg               =  cfTryCStr(xTempTbl(63,0))
	        apstrShohinInfo_MakerCd              =  cfTryCStr(xTempTbl(64,0))
	        apstrShohinInfo_MakerPrvCd           =  cfTryCStr(xTempTbl(65,0))
	        apstrShohinInfo_CmGoodsCd            =  cfTryCStr(xTempTbl(66,0))
	        apstrITFCd                           =  cfNullToDefault(cfTryCStr(xTempTbl(67,0)),"0")
	        
	        If apstrShohinInfo_ShohinNmLong <> "" Then  
	            '商品情報に登録があれば
	            
	            '--**Rev 14.7.9 
	            '  商品情報管理区分は関連付け設定に関わらず、
	            '  M_業者企業食材の値をそのまま表示するように変更
	            'apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE
	            
	            If apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE Then
	            '商品情報の初期設定を保持
	                apstrShohinInfo_DefaultShohinNmLong = apstrShohinInfo_ShohinNmLong
	            End If
	            
	            If apstrShohinInfo_KigyoCd = 0 Then
	                apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_ALL
	            Else
	                apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_EACH
	            End If
	        End If
	        
	        
	    End If
	    
	    '店舗単価の計算
	    apcurOldTenpoBaikaResult		 = afCalculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
		apcurNewTenpoBaikaResult		 = afCalculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
		apcurCurrent_OldTenpoBaikaResult = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
		apcurCurrent_NewTenpoBaikaResult = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
	    
	    '変更前の情報を設定（企業食材CD）
	    apstrKigyoShokuzaiCd_Before = apstrKigyoShokuzaiCd
	    
	    '変更前の情報を設定（単価変更支援時に使用）
	    apstrNewTankaBeginDate_Before       = apstrNewTankaBeginDate
	    apcurOldHonbuBaika_Before           = apcurOldHonbuBaika
	    apcurOldTenpoBaikaResult_Before     = apcurOldTenpoBaikaResult
	    apcurNewHonbuBaika_Beofre           = apcurNewHonbuBaika
	    apcurNewTenpoBaikaResult_Before     = apcurNewTenpoBaikaResult
	    
	    
	    
	    afGetGyoshaShokuzaiData = True
	End Select
    
    Set xParameterList = Nothing
End Function

Function afGetGyoshaShokuzaiData_TankaN(ByVal vlngShokuzaiId, ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afGetGyoshaShokuzaiData_TankaN
'*  機能概要    : 業者食材データの取得処理(N価情報)
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*              : ByVal vSeqNo            ：食材ID枝番(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetGyoshaShokuzaiData_TankaN = False
	
	Set xParameterList = New ParameterList
	
    xSql = "SELECT"
    '--業者情報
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
    '--企業情報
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
    Call xParameterList.AddNumeric(vSeqNo, 1, 0)			'食材ID枝番:Numeric(1, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyoshaShokuzaiData_TankaN(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    If vSeqNo = 2 Then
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
		    apintCurrent_NewTenpoTankaTekiyouKubun_2 = apintNewTenpoTankaTekiyouKubun_2
		    apintCurrent_HacchuTani_2				 = apintHacchuTani_2
		    apcurCurrent_HacchuIrisu_2				 = apcurHacchuIrisu_2
		    apstrCurrent_ShokuzaiBikou_2			 = apstrShokuzaiBikou_2
		    apcurCurrent_PrevOldHonbuBaika_2		 = apcurPrevOldHonbuBaika_2
		    apcurCurrent_PrevOldTenpoBaika_2		 = apcurPrevOldTenpoBaika_2
		    apcurCurrent_PrevNewHonbuBaika_2		 = apcurPrevNewHonbuBaika_2
		    apcurCurrent_PrevNewTenpoBaika_2		 = apcurPrevNewTenpoBaika_2
		
		ElseIf vSeqNo = 3 Then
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
			apintCurrent_NewTenpoTankaTekiyouKubun_3 = apintNewTenpoTankaTekiyouKubun_3
			apintCurrent_HacchuTani_3				 = apintHacchuTani_3
			apcurCurrent_HacchuIrisu_3				 = apcurHacchuIrisu_3
			apstrCurrent_ShokuzaiBikou_3			 = apstrShokuzaiBikou_3
			apcurCurrent_PrevOldHonbuBaika_3		 = apcurPrevOldHonbuBaika_3
			apcurCurrent_PrevOldTenpoBaika_3		 = apcurPrevOldTenpoBaika_3
			apcurCurrent_PrevNewHonbuBaika_3		 = apcurPrevNewHonbuBaika_3
			apcurCurrent_PrevNewTenpoBaika_3		 = apcurPrevNewTenpoBaika_3
		End If
	Case Else
		'SQL_SUCCESS
		If vSeqNo = 2 Then
		    apblnEnableTanka_2 = True
		    apcurOldHonbuBaika_2					 = cfTryCCur(xTempTbl(0,0), 0)
		    apcurOldTenpoBaika_2					 = cfTryCCur(xTempTbl(1,0), 0)
		    apintOldTenpoTankaTekiyouKubun_2		 = cfTryCLng(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		    apcurNewHonbuBaika_2					 = cfTryCCur(xTempTbl(4,0), 0)
		    apcurNewTenpoBaika_2					 = cfTryCCur(xTempTbl(5,0), 0)
		    apintNewTenpoTankaTekiyouKubun_2		 = cfTryCLng(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		    apintHacchuTani_2						 = cfTryCLng(xTempTbl(7,0), 0)
		    apcurHacchuIrisu_2						 = cfTryCCur(xTempTbl(8,0), 1)
		    apstrShokuzaiBikou_2					 = cfTryCStr(xTempTbl(9,0))
		    apcurPrevOldHonbuBaika_2				 = cfTryCCur(xTempTbl(10,0), 0)
		    apcurPrevOldTenpoBaika_2				 = cfTryCCur(xTempTbl(11,0), 0)
		    apcurPrevNewHonbuBaika_2				 = cfTryCCur(xTempTbl(13,0), 0)
		    apcurPrevNewTenpoBaika_2				 = cfTryCCur(xTempTbl(14,0), 0)
		    
		    apcurCurrent_OldHonbuBaika_2			 = cfTryCCur(xTempTbl(15,0), 0)
		    apcurCurrent_OldTenpoBaika_2			 = cfTryCCur(xTempTbl(16,0), 0)
		    apintCurrent_OldTenpoTankaTekiyouKubun_2 = cfTryCLng(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		    apcurCurrent_NewHonbuBaika_2			 = cfTryCCur(xTempTbl(19,0), 0)
		    apcurCurrent_NewTenpoBaika_2			 = cfTryCCur(xTempTbl(20,0), 0)
		    apintCurrent_NewTenpoTankaTekiyouKubun_2 = cfTryCLng(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
		    apintCurrent_HacchuTani_2				 = cfTryCLng(xTempTbl(22,0), 0)
		    apcurCurrent_HacchuIrisu_2				 = cfTryCCur(xTempTbl(23,0), 1)
		    apstrCurrent_ShokuzaiBikou_2			 = cfTryCStr(xTempTbl(24,0))
		    apcurCurrent_PrevOldHonbuBaika_2		 = cfTryCCur(xTempTbl(25,0), 0)
		    apcurCurrent_PrevOldTenpoBaika_2		 = cfTryCCur(xTempTbl(26,0), 0)
		    apcurCurrent_PrevNewHonbuBaika_2		 = cfTryCCur(xTempTbl(28,0), 0)
		    apcurCurrent_PrevNewTenpoBaika_2		 = cfTryCCur(xTempTbl(29,0), 0)
		    
		    apcurOldTenpoBaikaResult_2			 = afCalculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		    apcurNewTenpoBaikaResult_2			 = afCalculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		    apcurCurrent_OldTenpoBaikaResult_2	 = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		    apcurCurrent_NewTenpoBaikaResult_2	 = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
		    
		    '変更前の情報を設定（単価変更支援時に使用）
	        apcurOldHonbuBaika_2_Before           = apcurOldHonbuBaika_2
	        apcurOldTenpoBaikaResult_2_Before     = apcurOldTenpoBaikaResult_2
	        apcurNewHonbuBaika_2_Beofre           = apcurNewHonbuBaika_2
	        apcurNewTenpoBaikaResult_2_Before     = apcurNewTenpoBaikaResult_2
		
		ElseIf vSeqNo = 3 Then
		    apblnEnableTanka_3 = True
			apcurOldHonbuBaika_3					 = cfTryCCur(xTempTbl(0,0), 0)
			apcurOldTenpoBaika_3					 = cfTryCCur(xTempTbl(1,0), 0)
			apintOldTenpoTankaTekiyouKubun_3		 = cfTryCLng(xTempTbl(2,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
			apcurNewHonbuBaika_3					 = cfTryCCur(xTempTbl(4,0), 0)
			apcurNewTenpoBaika_3					 = cfTryCCur(xTempTbl(5,0), 0)
			apintNewTenpoTankaTekiyouKubun_3		 = cfTryCLng(xTempTbl(6,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
			apintHacchuTani_3						 = cfTryCLng(xTempTbl(7,0), 0)
			apcurHacchuIrisu_3						 = cfTryCCur(xTempTbl(8,0), 1)
			apstrShokuzaiBikou_3					 = cfTryCStr(xTempTbl(9,0))
			apcurPrevOldHonbuBaika_3				 = cfTryCCur(xTempTbl(10,0), 0)
			apcurPrevOldTenpoBaika_3				 = cfTryCCur(xTempTbl(11,0), 0)
			apcurPrevNewHonbuBaika_3				 = cfTryCCur(xTempTbl(13,0), 0)
			apcurPrevNewTenpoBaika_3				 = cfTryCCur(xTempTbl(14,0), 0)
			
			apcurCurrent_OldHonbuBaika_3			 = cfTryCCur(xTempTbl(15,0), 0)
			apcurCurrent_OldTenpoBaika_3			 = cfTryCCur(xTempTbl(16,0), 0)
			apintCurrent_OldTenpoTankaTekiyouKubun_3 = cfTryCLng(xTempTbl(17,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
			apcurCurrent_NewHonbuBaika_3			 = cfTryCCur(xTempTbl(19,0), 0)
			apcurCurrent_NewTenpoBaika_3			 = cfTryCCur(xTempTbl(20,0), 0)
			apintCurrent_NewTenpoTankaTekiyouKubun_3 = cfTryCLng(xTempTbl(21,0), P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
			apintCurrent_HacchuTani_3				 = cfTryCLng(xTempTbl(22,0), 0)
			apcurCurrent_HacchuIrisu_3				 = cfTryCCur(xTempTbl(23,0), 1)
			apstrCurrent_ShokuzaiBikou_3			 = cfTryCStr(xTempTbl(24,0))
			apcurCurrent_PrevOldHonbuBaika_3		 = cfTryCCur(xTempTbl(25,0), 0)
			apcurCurrent_PrevOldTenpoBaika_3		 = cfTryCCur(xTempTbl(26,0), 0)
			apcurCurrent_PrevNewHonbuBaika_3		 = cfTryCCur(xTempTbl(28,0), 0)
			apcurCurrent_PrevNewTenpoBaika_3		 = cfTryCCur(xTempTbl(29,0), 0)
			
			apcurOldTenpoBaikaResult_3			 = afCalculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
			apcurNewTenpoBaikaResult_3			 = afCalculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
			apcurCurrent_OldTenpoBaikaResult_3	 = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
			apcurCurrent_NewTenpoBaikaResult_3	 = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3) 
			
			'変更前の情報を設定（単価変更支援時に使用）
	        apcurOldHonbuBaika_3_Before           = apcurOldHonbuBaika_3
	        apcurOldTenpoBaikaResult_3_Before     = apcurOldTenpoBaikaResult_3
	        apcurNewHonbuBaika_3_Beofre           = apcurNewHonbuBaika_3
	        apcurNewTenpoBaikaResult_3_Before     = apcurNewTenpoBaikaResult_3 
		
		End If
	End Select
	
	Set xParameterList = Nothing
	
	afGetGyoshaShokuzaiData_TankaN = True
End Function

Function afGetKigyoShokuzaiData(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetKigyoShokuzaiData
'*  機能概要    : 企業食材データの取得処理
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKigyoShokuzaiData = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
    xSql = xSql & " [M_企業食材].[企業食材名称]"
    xSql = xSql & " ,[M_企業食材].[企業食材ｶﾅ名称]"
    xSql = xSql & " ,[M_企業食材].[大分類CD]"
    xSql = xSql & " ,[M_企業食材].[中分類CD]"
    xSql = xSql & " FROM [M_企業食材]"
    xSql = xSql & " WHERE ( [M_企業食材].[旧食材ID] = ? "
        Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
    xSql = xSql & " OR [M_企業食材].[新食材ID] = ? )"
        Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)
    xSql = xSql & " AND [M_企業食材].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShokuzaiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
	    'SQL_SUCCESS
	    apstrKigyoShokuzaiName = cfTryCStr(xTempTbl(0,0))
	    apstrKigyoShokuzaiKanaName = cfTryCStr(xTempTbl(1,0))
	    apintDaiBunruiCd = cfTryCLng(xTempTbl(2,0),apintDaiBunruiCd)    'データが取れなければ業者食材マスタのデータ
	    apintChuBunruiCd = cfTryCLng(xTempTbl(3,0),apintChuBunruiCd)    'データが取れなければ業者食材マスタのデータ
	End Select
    
    Set xParameterList = Nothing
    
	afGetKigyoShokuzaiData = True

End Function

Function afGetRejectReason(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetRejectReason
'*  機能概要    : 却下理由の取得
'*  引数        : ByVal vlngShokuzaiId     ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.04.15  食材却下 by 樋野
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempResult
    Dim xstrNewRejectReason				'コメント 改行のみ時用
   
	
	
	afGetRejectReason = False
	
	Set xParameterList = New ParameterList
	
	xSql = " SELECT [M_業者企業食材_承認履歴].[却下理由] "
    xSql = xSql & " FROM [M_業者企業食材_承認履歴] WITH (NOLOCK) "
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_業者企業食材_承認履歴 TMP "
    xSql = xSql & " 	WHERE TMP.食材ID = [M_業者企業食材_承認履歴].食材ID "
    xSql = xSql & " 	AND TMP.更新日時 > [M_業者企業食材_承認履歴].更新日時  "
    xSql = xSql & " ) "
'    xSql = xSql & " SELECT MAX([M_業者企業食材_承認履歴] .[更新日時]) AS 最新更新日時 "
'    xSql = xSql & " FROM [M_業者企業食材_承認履歴]   "
    xSql = xSql & " AND [M_業者企業食材_承認履歴] .[食材ID] = ? "
        Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)	'食材ID:Numeric(12, 0)  
    xSql = xSql & " AND [M_業者企業食材_承認履歴].[ステータス] IN  (8,9) "
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTempResult, "afGetRejectReason(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
		apstrRejectReason = ""
	Case Else
		'SQL_SUCCESS
		'apstrRejectReason = cfTryCStr(xTempResult)
		xstrNewRejectReason = cfTryCStr(xTempResult)
        apstrRejectReason = afNewLineCharDel(xstrNewRejectReason)
    End Select
	
	Set xParameterList = Nothing
	
	afGetRejectReason = True

End Function

Function afGetTaniDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetTaniDataList
'*  機能概要    : 単位データリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetTaniDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [単位CD]"
	xSql = xSql & ",[単位名称]"
	xSql = xSql & " FROM [M_単位] WITH(NOLOCK)"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [単位CD]"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetTaniDataList(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetTaniDataList(touroku_function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		afGetTaniDataList = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetKigyoDataList(ByVal vstrKitenDay, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetKigyoDataList
'*  機能概要    : 企業リストの取得処理
'*  引数        : ByVal vstrKitenDay　： 基点日(IN)
'*              : ByRef rListTbl      ：リストデータ(OUT)
'*              : ByRef rListCnt      ：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetKigyoDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業選択].[企業CD]"
	xSql = xSql & ",[M_企業].[企業略称]"
	xSql = xSql & " FROM [M_企業選択] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_企業]"
	xSql = xSql & " ON [M_企業選択].[企業CD] = [M_企業].[企業CD]"
	xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	'--閉店店舗の絞り込み
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION, False, aplngLogonShiiresakiCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
	xSql = xSql & ")"
	'--食材登録ルールによる絞り込み
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & " SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",Max([仕入先CD]) AS 仕入先CD"
	xSql = xSql & " FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[仕入先CD] in (0,?)"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	    xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[更新権限区分] = 1"
	Else
	    xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[新規登録権限区分] = 1"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [M_食材登録ﾙｰﾙ].[企業CD] ) AS WK_ﾙｰﾙ "
	xSql = xSql & " WHERE WK_ﾙｰﾙ.[企業CD] = [M_企業選択].[企業CD]"
	xSql = xSql & " AND WK_ﾙｰﾙ.[仕入先CD] = [M_企業選択].[仕入先CD]"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_企業選択].[企業CD]"
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetKigyoDataList(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
	    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
	        afGetKigyoDataList = True
	    Else
	        apintDefault_ErrCd = P_CON_ERROR_CODE_UNAVAIRABLE_FOR_TOUROKURULE
		    Call csOutputSqlLogError_Param("afGetKigyoDataList(touroku_function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		End If
	Case Else
		'SQL_SUCCESS
		afGetKigyoDataList = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetShiiresakiOptionalHaisouPatternDataList(ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afGetShiiresakiOptionalHaisouPatternDataList
'*  機能概要    : 仕入先追加配送パターンデータの取得処理
'*  引数        : ByVal vlngShokuzaiId    ：食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetShiiresakiOptionalHaisouPatternDataList = False
	apstrOptionalHaisouPattern = ""
	apstrOptionalHaisouPatternName = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	'xSql = xSql & ",CASE [M_配送部門追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '') END AS 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " FROM [M_仕入先追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = [M_仕入先追加配送ﾊﾟﾀｰﾝ].[企業CD]"
	xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = [M_仕入先追加配送ﾊﾟﾀｰﾝ].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " WHERE [M_仕入先追加配送ﾊﾟﾀｰﾝ].[食材ID] = ?"
	
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)		'食材ID:Numeric(12, 0)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresakiOptionalHaisouPatternDataList(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		Call csOutputSqlLogDebug_Param("afGetShiiresakiOptionalHaisouPatternDataList(touroku_function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, apblnConst_DebugMode)
		afGetShiiresakiOptionalHaisouPatternDataList = True
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
			If xIdx > 0 Then
				apstrOptionalHaisouPattern = apstrOptionalHaisouPattern & ","
				apstrOptionalHaisouPatternName = apstrOptionalHaisouPatternName & ", "
			End If
			apstrOptionalHaisouPattern = apstrOptionalHaisouPattern & xTempTbl(0, xIdx)
			apstrOptionalHaisouPatternName = apstrOptionalHaisouPatternName & xTempTbl(1, xIdx)
		Next
		afGetShiiresakiOptionalHaisouPatternDataList = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExistHacchuControl(ByRef rblnExistHacchuControl)
'************************************************************************
'*  関数名      : Function afIsExistHacchuControl
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]存在フラグの取得処理
'*  引数        : ByRef rblnExistHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	
	afIsExistHacchuControl = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchuControl(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		rblnExistHacchuControl = False
		afIsExistHacchuControl = True
	Case Else
		'SQL_SUCCESS
		rblnExistHacchuControl = True
		afIsExistHacchuControl = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExistShiiresakiHaisouPattern(ByRef rblnExistShiiresakiHaisouPattern)
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiHaisouPattern
'*  機能概要    : [M_仕入先配送ﾊﾟﾀｰﾝ]存在フラグの取得処理
'*  引数        : ByRef rblnExistShiiresakiHaisouPattern：[M_仕入先配送ﾊﾟﾀｰﾝ]存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	
	afIsExistShiiresakiHaisouPattern = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistShiiresakiHaisouPattern(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		rblnExistShiiresakiHaisouPattern = False
		afIsExistShiiresakiHaisouPattern = True
	Case Else
		'SQL_SUCCESS
		rblnExistShiiresakiHaisouPattern = True
		afIsExistShiiresakiHaisouPattern = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetRegistRule(ByRef rRegistRule)
'************************************************************************
'*  関数名      : Function afGetRegistRule
'*  機能概要    : 食材登録ルールマスタデータの取得処理
'*  引数        : ByRef rRegistRule：食材登録ルールマスタデータ格納用オブジェクト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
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
	
	xSql = xSql & " WHERE 現設定ﾙｰﾙ.[仕入先CD] in (0, ?) "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	If aplngKigyoCd <> 0 Then
	    xSql = xSql & " AND 現設定ﾙｰﾙ.[企業CD] = ? "
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
	End If
	xSql = xSql & " ORDER BY 現設定ﾙｰﾙ.[仕入先CD] DESC"
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetRegistRule(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	Case SQL_DATA_NONE
		Set rRegistRule = New RegistRule
		Set xParameterList = Nothing
		afGetRegistRule = True
		Exit Function
	Case Else
		'SQL_SUCCESS
		Set rRegistRule = New RegistRule
		With rRegistRule
			.intKigyoShokuzaiCdKetaKubun			 = cfTryCLng(xTempTbl(0,0), 0)
			.intKigyoShokuzaiCdKetasu				 = cfTryCLng(xTempTbl(1,0), 0)
			.intKigyoShokuzaiCdPrefixKubun			 = cfTryCLng(xTempTbl(2,0), 0)
			.strKigyoShokuzaiCdPrefix				 = cfTryCStr(xTempTbl(3,0))
			.intCodeRangeKubun						 = cfTryCLng(xTempTbl(4,0), 0)
			.strCodeRangeFrom						 = cfTryCStr(xTempTbl(5,0))
			.strCodeRangeTo							 = cfTryCStr(xTempTbl(6,0))
			.intAutoNumberKubun						 = cfTryCLng(xTempTbl(7,0), 0)
			.strShokuzaiNamingRule					 = cfTryCStr(xTempTbl(8,0))
			.intRegistAuthority						 = cfTryCLng(xTempTbl(9,0), 0)
			.intUpdateAuthority						 = cfTryCLng(xTempTbl(10,0), 0)
			.intKigyoShokuzaiCdInputControl			 = cfTryCLng(xTempTbl(11,0), 0)
			.intKigyoShokuzaiNameInputControl		 = cfTryCLng(xTempTbl(12,0), 0)
			.intKigyoShokuzaiKanaNameInputControl	 = cfTryCLng(xTempTbl(13,0), 0)
			.intKikakuInputControl					 = cfTryCLng(xTempTbl(14,0), 0)
			.intDaibunruiInputControl				 = cfTryCLng(xTempTbl(15,0), 0)
			.intDaibunruiInputControlDefaultKubun	 = cfTryCLng(xTempTbl(16,0), 0)
			.intDaibunruiInputControlDefaultValue	 = cfTryCLng(xTempTbl(17,0), 0)
			.intChubunruiInputControl				 = cfTryCLng(xTempTbl(18,0), 0)
			.intChubunruiInputControlDefaultKubun	 = cfTryCLng(xTempTbl(19,0), 0)
			.intChubunruiInputControlDefaultValue	 = cfTryCLng(xTempTbl(20,0), 0)
			.intKigyoKikakuIninKubun				 = cfTryCLng(xTempTbl(21,0), 0)
			.intGyoshaShokuzaiCdShoninTsuchi		 = cfTryCLng(xTempTbl(22,0), 0)
			.intGyoshaShokuzaiNameShoninTsuchi		 = cfTryCLng(xTempTbl(23,0), 0)
			.intGyoshaShokuzaiKanaNameShoninTsuchi	 = cfTryCLng(xTempTbl(24,0), 0)
			.intKikakuShoninTsuchi					 = cfTryCLng(xTempTbl(25,0), 0)
			.intKikakuKanaShoninTsuchi				 = cfTryCLng(xTempTbl(26,0), 0)
			.intHaisouPatternShoninTsuchi			 = cfTryCLng(xTempTbl(27,0), 0)
			.intSoubahinBaikaChangeShoninTsuchi		 = cfTryCLng(xTempTbl(28,0), 0)
			.intShohinInfoKanriUpdateAuthority       = cfTryCLng(xTempTbl(29,0), 0)
		End With
		afGetRegistRule = True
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTorihikisetteiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [N価使用区分]"
	xSql = xSql & " FROM [M_取引設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			        '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTorihikisetteiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		rblnUseNKaKubun = False
		afGetTorihikisetteiData = True
	Case Else
		'SQL_SUCCESS
		rblnUseNKaKubun = (CLng(xTempTbl(0,0)) = 1)
		afGetTorihikisetteiData = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetKigyoShiiresakiData(ByRef rintGyoshaIninFlg, ByRef rintForceReflectTenpoTankaKubun)
'************************************************************************
'*  関数名      : Function afGetKigyoShiiresakiData
'*  機能概要    : 企業仕入先マスタデータの取得処理
'*  引数        : ByRef rintGyoshaIninFlg               : 業者委任ﾌﾗｸﾞ
'*              : ByRef rintForceReflectTenpoTankaKubun : 店舗単価強制自動反映区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKigyoShiiresakiData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [業者委任ﾌﾗｸﾞ]"
	xSql = xSql & ",[店舗単価強制自動反映区分]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoShiiresakiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
	    rintGyoshaIninFlg               = 0
		rintForceReflectTenpoTankaKubun = 0
		afGetKigyoShiiresakiData = True
	Case Else
		'SQL_SUCCESS
		rintGyoshaIninFlg               = cfTryCLng((xTempTbl(0,0)),0)
		rintForceReflectTenpoTankaKubun = cfTryCLng((xTempTbl(1,0)),0)
		afGetKigyoShiiresakiData = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetShiiresakiMasterData(ByRef rblnUseFDBKubun)
'************************************************************************
'*  関数名      : Function afGetShiiresakiMasterData
'*  機能概要    : 仕入先マスタデータの取得処理
'*  引数        : ByRef rblnUseFDBKubun : [M_仕入先].[FDB使用区分](OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : マスタ機能で使用
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetShiiresakiMasterData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [FDB使用区分]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresakiMasterData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Call csOutputSqlLogError_Param("afGetShiiresakiMasterData(touroku_function_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rblnUseFDBKubun = (CLng(xTempTbl(0,0)) = 1)
		afGetShiiresakiMasterData = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetMaxCode(ByVal vRegistRule, ByRef rstrMaxCode)
'************************************************************************
'*  関数名    : Function afGetMaxCode
'*  機能概要  : 現使用コード最大値の取得処理
'*  引数      : ByVal vRegistRule：食材登録ルールマスタデータ格納用オブジェクト(IN)
'*            : ByRef rstrMaxCode：現使用コード最大値(OUT)
'*  戻り値    : True:正常時、False:異常時
'*  備考      :
'*  更新履歴  : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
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
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [企業食材CD] BETWEEN ? AND ?"
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodeFrom, 13)		'企業食材CD:Varchar(13)
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodeTo, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " AND [企業食材CD] LIKE ?"
		Call xParameterList.AddVarchar(.KigyoShokuzaiCodePattern, Len(.KigyoShokuzaiCodePattern))	'企業食材CD:Varchar(13)
	End With
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrMaxCode, "afGetMaxCode(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		rstrMaxCode = ""
		afGetMaxCode = True
	Case Else
		'SQL_SUCCESS
		rstrMaxCode = CStr(cfNullToDefault(rstrMaxCode, ""))
		afGetMaxCode = True
	End Select
	
	Set xParameterList = Nothing
	
End Function




Function afGetAutoApproveKubun(ByRef rintAutoApproveKubun, ByRef rintAutoSwitchKubun, ByRef rblnKigyoShiiresakiExistFlg)
'************************************************************************
'*  関数名      : Function afGetAutoApproveKubun
'*  機能概要    : 検証用の自動承認区分/食材自動切換区分の取得
'*  引数        : ByRef rintAutoApproveKubun : 自動承認区分
'*              : ByRef rintAutoSwitchKubun  : 食材自動切換区分
'*              : ByRef rblnKigyoShiiresakiExistFlg : M_企業仕入先存在ﾌﾗｸﾞ
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 企業仕入先マスタの存在チェックも兼ねる
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  　　　　    : Rev 14.06.10  項目「食材自動切替区分」追加 by 江崎
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xList()
	Dim xRecCnt
	
	afGetAutoApproveKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & "  [食材自動承認区分]"
	xSql = xSql & " ,[食材自動切換区分]"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRecCnt, xList, "afGetAutoApproveKubun(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
	    rblnKigyoShiiresakiExistFlg = False
	    rintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_NONE
	    rintAutoSwitchKubun = P_CON_AUTOSWITCH_KUBUN_OFF
	Case SQL_SUCCESS
	    rintAutoApproveKubun = cfTryCLng(xList(0, 0), 0)
	    rintAutoSwitchKubun = cfTryCLng(xList(1, 0),0)
	    rblnKigyoShiiresakiExistFlg = True
	End Select 
	
	afGetAutoApproveKubun = True
	
	Set xParameterList = Nothing
    
End Function


Function afGetShokuzaiIraiData(ByVal vstrSessionId, ByVal vstrSysDate, ByVal vstrServerNm, ByVal vlngKeyId)
'************************************************************************
'*  関数名      : Function afGetShokuzaiIraiData
'*  機能概要    : 食材登録依頼一覧データの取得処理
'*  引数        : ByVal vstrSessionId ：SESSIONID(IN)
'*              : ByVal vstrSysDate   ：作成日時(IN)
'*              : ByVal vstrServerNm  ：サーバー名(IN)
'*              : ByVal vlngKeyId     ：ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 13.12.24  新規作成 by 佐藤
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

    Const X_CON_COL_KIGYO_CD = 0
    Const X_CON_COL_KIGYOSHOKUZAI_CD = 1
    Const X_CON_COL_KIGYOSHOKUZAI_NM = 2
    Const X_CON_COL_KIGYOSHOKUZAI_NM_KANA = 3
    Const X_CON_COL_KIKAKU = 4
    Const X_CON_COL_DAIBUNRUI_CD = 5
    Const X_CON_COL_HONBU_TANKA = 6
    Const X_CON_COL_TENPO_TANKA = 7
    Const X_CON_COL_HACCHU_CD = 8

	
	afGetShokuzaiIraiData = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
    xSql = xSql & " [企業CD]"
    xSql = xSql & " ,[企業食材CD]"
    xSql = xSql & " ,[企業食材名称]"
    xSql = xSql & " ,[企業食材ｶﾅ名称]"
    xSql = xSql & " ,[規格]"
    xSql = xSql & " ,[大分類CD]"
    xSql = xSql & " ,[本部単価]"
    xSql = xSql & " ,[店舗単価]"
    xSql = xSql & " ,[発注単位CD]"
    xSql = xSql & " FROM [WJ_食材登録依頼一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE  [SESSIONID] = ? "
    Call xParameterList.AddVarchar(vstrSessionId, 20)	    'SESSIONID:Varchar(20)
    xSql = xSql & " AND [作成日時] = ? "
    Call xParameterList.AddVarchar(vstrSysDate, 19)		    '作成日時:Varchar(19)
    xSql = xSql & " AND [サーバー名] = ? "
    Call xParameterList.AddVarchar(vstrServerNm, 20)		'サーバー名:Varchar(20)
    xSql = xSql & " AND [ID] = ? "
    Call xParameterList.AddNumeric(vlngKeyId, 12, 0)		'ID:Numeric(12, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShokuzaiIraiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
	    'SQL_SUCCESS
        aplngKigyoCd =  cfTryCLng(xTempTbl(X_CON_COL_KIGYO_CD,0),0)
        apstrKigyoShokuzaiCd =  cfTryCStr(xTempTbl(X_CON_COL_KIGYOSHOKUZAI_CD,0))
        apstrKigyoShokuzaiName =  cfTryCStr(xTempTbl(X_CON_COL_KIGYOSHOKUZAI_NM,0))
        apstrKigyoShokuzaiKanaName =  cfTryCStr(xTempTbl(X_CON_COL_KIGYOSHOKUZAI_NM_KANA,0))
        apstrGyoshaShokuzaiName =  cfTryCStr(xTempTbl(X_CON_COL_KIGYOSHOKUZAI_NM,0))
        apstrGyoshaShokuzaiKanaName =  cfTryCStr(xTempTbl(X_CON_COL_KIGYOSHOKUZAI_NM_KANA,0))
        apstrKikakuName =  cfTryCStr(xTempTbl(X_CON_COL_KIKAKU,0))
        apintDaiBunruiCd =  cfTryCLng(xTempTbl(X_CON_COL_DAIBUNRUI_CD,0),0)
        apcurOldHonbuBaika =  cfTryCStr(xTempTbl(X_CON_COL_HONBU_TANKA,0))
        apcurOldTenpoBaika =  cfTryCStr(xTempTbl(X_CON_COL_TENPO_TANKA,0))
        apintHacchuTani =  cfTryCLng(xTempTbl(X_CON_COL_HACCHU_CD,0),0)
        apintTankaTani =  cfTryCLng(xTempTbl(X_CON_COL_HACCHU_CD,0),0)
	End Select
    
    Set xParameterList = Nothing
    
	afGetShokuzaiIraiData = True

End Function

Function afGetMitsumoriIraiData(ByVal vstrSessionId, ByVal vstrSysDate, ByVal vstrServerNm, ByVal vlngKeyId)
'************************************************************************
'*  関数名      : Function afGetMitsumoriIraiData
'*  機能概要    : 見積依頼一覧データの取得処理
'*  引数        : ByVal vstrSessionId ：SESSIONID(IN)
'*              : ByVal vstrSysDate   ：作成日時(IN)
'*              : ByVal vstrServerNm  ：サーバー名(IN)
'*              : ByVal vlngKeyId     ：ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得値はモジュールグローバル変数に設定
'*  更新履歴    : Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
    Const X_CON_COL_TANKA_KAISHI = 0
    Const X_CON_COL_TANKA_SHURYO = 1
    Const X_CON_COL_BIKO = 2

    Const X_CON_BIKO_MAX = 77
    Const X_CON_BIKO_STA = 18

	afGetMitsumoriIraiData = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
    xSql = xSql & " [WJ_見積依頼一覧].[単価開始日]"
    xSql = xSql & " ,[WJ_見積依頼一覧].[単価終了日]"
    xSql = xSql & " ,CASE WHEN DATALENGTH(CONVERT(VARCHAR(100), [M_業者企業食材].[業者備考])) > ? THEN 1 ELSE 0 END "
    Call xParameterList.AddNumeric(X_CON_BIKO_MAX, 2, 0)		

    xSql = xSql & " FROM [WJ_見積依頼一覧] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK)"

    xSql = xSql & " ON [WJ_見積依頼一覧].[食材ID] = [M_業者企業食材].[食材ID]"

    xSql = xSql & " WHERE  [WJ_見積依頼一覧].[SESSIONID] = ? "
    Call xParameterList.AddVarchar(vstrSessionId, 20)	    'SESSIONID:Varchar(20)
    xSql = xSql & " AND [WJ_見積依頼一覧].[作成日時] = ? "
    Call xParameterList.AddVarchar(vstrSysDate, 19)		    '作成日時:Varchar(19)
    xSql = xSql & " AND [WJ_見積依頼一覧].[サーバー名] = ? "
    Call xParameterList.AddVarchar(vstrServerNm, 20)		'サーバー名:Varchar(20)
    xSql = xSql & " AND [WJ_見積依頼一覧].[ID] = ? "
    Call xParameterList.AddNumeric(vlngKeyId, 12, 0)		'ID:Numeric(12, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMitsumoriIraiData(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
	    'SQL_SUCCESS
        apstrNewTankaBeginDate_Edit =  cfTryCStr(xTempTbl(X_CON_COL_TANKA_KAISHI,0)) 

        '単価終了日を考慮するのは、"9999/99/99"以外の場合のみ
        If (cfTryCStr(xTempTbl(X_CON_COL_TANKA_SHURYO,0)) <> P_CON_DATE_ALL_9) Then

            '【業者備考】にすでに『単価終了日：』が登録されている場合は、日付のみを書き換える
            If (Left(apstrShokuzaiBikou,6) = P_CON_TANKASHURYO_DISP) Then
                apstrShokuzaiBikou = P_CON_TANKASHURYO_DISP + cfTryCStr(xTempTbl(X_CON_COL_TANKA_SHURYO,0)) + " " + Mid(apstrShokuzaiBikou,X_CON_BIKO_STA)
            Else
                '単価終了日を前にくっつけて表示するのは、備考が77文字以内の場合のみ
                If (cfTryCLng(xTempTbl(X_CON_COL_BIKO,0),0) = 0) Then
                    apstrShokuzaiBikou = P_CON_TANKASHURYO_DISP + cfTryCStr(xTempTbl(X_CON_COL_TANKA_SHURYO,0)) + " " + apstrShokuzaiBikou
                End If
            End If            
        End If

	End Select
    
    Set xParameterList = Nothing
    
	afGetMitsumoriIraiData = True

End Function
'******
'*----- 確認画面・データチェック用の関数群
'******

Function afValidate_SoubahinShiyouKubun(ByRef rintSoubahinShiyouKubun)
'************************************************************************
'*  関数名      : Function afValidate_SoubahinShiyouKubun
'*  機能概要    : 検証用の相場品使用区分の取得
'*  引数        : ByRef rintSoubahinShiyouKubun : 相場品使用区分
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [相場品使用区分]"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	afValidate_SoubahinShiyouKubun = cfGetSearchData_Param(xSql, xParameterList, rintSoubahinShiyouKubun, "afValidate_SoubahinShiyouKubun(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistGyoshaShokuzaiCd()
'************************************************************************
'*  関数名      : Function afValidate_ExistGyoshaShokuzaiCd
'*  機能概要    : 業者企業食材マスタ・業者食材CD存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'業者CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	
	
	afValidate_ExistGyoshaShokuzaiCd = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistGyoshaShokuzaiCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistKigyoShokuzaiCd_Gyosha()
'************************************************************************
'*  関数名      : Function afValidate_ExistKigyoShokuzaiCd_Gyosha
'*  機能概要    : 業者企業食材マスタ・企業食材CD存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [食材ID] <> ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'業者CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	
	afValidate_ExistKigyoShokuzaiCd_Gyosha = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistKigyoShokuzaiCd_Gyosha(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistGyoshaShokuzaiByShokuzaiId(ByRef rstrGyoshaShokuzaiCd)
'************************************************************************
'*  関数名      : Function afValidate_ExistGyoshaShokuzaiByShokuzaiId
'*  機能概要    : 業者企業食材存在チェック(食材IDから)
'*  引数        : ByRef rstrGyoshaShokuzaiCd   : 業者食材CD
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [業者食材CD]"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	afValidate_ExistGyoshaShokuzaiByShokuzaiId = cfGetSearchData_Param(xSql, xParameterList, rstrGyoshaShokuzaiCd, "afValidate_ExistGyoshaShokuzaiByShokuzaiId(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistKigyoKoukaiSyohin()
'************************************************************************
'*  関数名      : Function afValidate_ExistKoukaiSyohin
'*  機能概要    : 企業公開商品存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.10.15  新規作成 by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " TOP 1 指定業者CD"
	xSql = xSql & "  FROM [M_FDBﾒｰｶｰ登録商品]"
	xSql = xSql & " WHERE [M_FDBﾒｰｶｰ登録商品].[指定業者CD] = ?"
	xSql = xSql & "   AND [M_FDBﾒｰｶｰ登録商品].[メーカーコード] = ?"
	xSql = xSql & "   AND [M_FDBﾒｰｶｰ登録商品].[メーカープライベートコード] = ?"
	xSql = xSql & "   AND [M_FDBﾒｰｶｰ登録商品].[共通商品コード] = ?"
	xSql = xSql & "   AND [M_FDBﾒｰｶｰ登録商品].[企業公開商品ﾌﾗｸﾞ] = 1"
	
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	 '業者CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerCd, 9)	     'メーカーコード:Varchar(9, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerPrvCd, 13)   'メーカープライベートコード:Varchar(13, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_CmGoodsCd, 13)    '共通商品コード:Varchar(13, 0)	
	
	afValidate_ExistKigyoKoukaiSyohin = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistKoukaiSyohin(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistKigyoKoukaiSyohinSettei()
'************************************************************************
'*  関数名      : Function afValidate_ExistKigyoKoukaiSyohinSettei
'*  機能概要    : 企業公開商品設定存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.15  新規作成 by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " TOP 1 仕入先CD"
	xSql = xSql & " FROM [M_FDB公開商品設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & "   AND [メーカーコード] = ?"
	xSql = xSql & "   AND [メーカープライベートコード] = ?"
	xSql = xSql & "   AND [共通商品コード] = ?"
	xSql = xSql & "   AND [仕入先CD] = 0"
	xSql = xSql & "   AND [業者CD]   = 0"
	
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	             '企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerCd, 9)	     'メーカーコード:Varchar(9, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerPrvCd, 13)   'メーカープライベートコード:Varchar(13, 0)
	Call xParameterList.AddVarchar(apstrShohinInfo_CmGoodsCd, 13)    '共通商品コード:Varchar(13, 0)	
	
	afValidate_ExistKigyoKoukaiSyohinSettei = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistKigyoKoukaiSyohinSettei(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_IsUpdatedByKigyo()
'************************************************************************
'*  関数名      : Function afValidate_IsUpdatedByKigyo
'*  機能概要    : 企業更新チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	xSql = xSql & " AND IsNull([企業反映日付],'')<>''"
	
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'業者CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
	
	afValidate_IsUpdatedByKigyo = cfIsExistData_Param(xSql, xParameterList, "afValidate_IsUpdatedByKigyo(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistKigyoShokuzaiCd_Kigyo()
'************************************************************************
'*  関数名    : Function afValidate_ExistKigyoShokuzaiCd_Kigyo
'*  機能概要  : 企業食材マスタ・企業食材CD存在チェック
'*  引数      : 無し
'*  戻り値    : SQL_NG        異常終了
'*            : SQL_DATA_NONE データ無し
'*            : SQL_SUCCESS   データあり
'*  備考      : 自動承認時のみ使用
'*  更新履歴  : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	afValidate_ExistKigyoShokuzaiCd_Kigyo = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistKigyoShokuzaiCd_Kigyo(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_RemovedHaisouPatternNoUsed(ByRef rTargetPattern)
'************************************************************************
'*  関数名      : Function afValidate_RemovedHaisouPatternNoUsed
'*  機能概要    : 発注締前の配送パターンのデータ有無
'*  引数        : ByRef rTargetPattern：対象の配送パターン(OUT)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xNewList
	Dim xOldList
	Dim xLossList()
	Dim xLossCount
	Dim xHaisouPatternCd
	Dim xFlg
	Dim xSql
	Dim xParameterList
	Dim xTempShiireCnt
	Dim xTempShiireTbl()
	Dim xTempShiireResult
	Dim xTempHonbuCnt
	Dim xTempHonbuTbl()
	Dim xTempHonbuResult
	Dim xIdx
	
	afValidate_RemovedHaisouPatternNoUsed = SQL_DATA_NONE
	
	rTargetPattern = ""
	
	
	'仕入先配送パターンリスト比較
	xNewList = afGetPatternList(apintHaisouPatternCd, apstrOptionalHaisouPattern)
	xOldList = afGetPatternList(apintOldHaisouPatternCd, apstrOldOptionalHaisouPattern)
	'初期化
	Erase xLossList
	xLossCount = 0
	'設定が削除された配送パターンCDの取得
	For Each xHaisouPatternCd In xOldList
		xFlg = True
		For xIdx = 0 To UBound(xNewList)
			If xHaisouPatternCd = xNewList(xIdx) Then
				xFlg = False
			End If
		Next
		If xFlg Then
			ReDim Preserve xLossList(xLossCount)
			xLossList(xLossCount) = xHaisouPatternCd
			xLossCount = xLossCount + 1
		End If
	Next
	If xLossCount > 0 Then
		For xIdx = 0 To UBound(xLossList)
			Call csOutputLogDebug("afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", "仕入先配送パターン:LossList(" & xIdx & ")=" & xLossList(xIdx), apblnConst_DebugMode)
		Next
		
		Set xParameterList = New ParameterList
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " 実績データ.[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & ",CASE 実績データ.[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称],'') END AS 配送ﾊﾟﾀｰﾝ名称"
		xSql = xSql & " FROM (SELECT"
		xSql = xSql & " [企業CD],[仕入先CD],[企業食材CD],[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & " FROM [H_発注F]"
		xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [H_発注F].[仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
		xSql = xSql & " AND [H_発注F].[企業食材CD] = ?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " AND [H_発注F].[発注締ﾌﾗｸﾞ] = 0"
		xSql = xSql & " AND [H_発注F].[発注数量] <> 0"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT"
		xSql = xSql & " [企業CD],[仕入先CD],[企業食材CD],[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & " FROM [H_発注予定F]"
		xSql = xSql & " WHERE [H_発注予定F].[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [H_発注予定F].[仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
		xSql = xSql & " AND [H_発注予定F].[企業食材CD] = ?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " AND [H_発注予定F].[発注予定数量] <> 0"
		xSql = xSql & " AND IsNull([H_発注予定F].[発注日],'') = ''"
		xSql = xSql & ") AS 実績データ"
		xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = 実績データ.[企業CD]"
		xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = 実績データ.[仕入先CD]"
		xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = 実績データ.[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & " WHERE 実績データ.[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND 実績データ.[企業食材CD] = ?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " AND 実績データ.[配送ﾊﾟﾀｰﾝCD] IN ("
		For xIdx = 0 To UBound(xLossList)
			If xIdx > 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(Trim(xLossList(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		Next
		xSql = xSql & ")"
		
		xTempShiireResult = cfMkArraySearchData_Param(xSql, xParameterList, xTempShiireCnt, xTempShiireTbl, "afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Set xParameterList = Nothing
		
		If afValidate_RemovedHaisouPatternNoUsed = SQL_DATA_NONE Then
			afValidate_RemovedHaisouPatternNoUsed = xTempShiireResult
		End If
		If afValidate_RemovedHaisouPatternNoUsed = SQL_NG Then
			Exit Function
		End If
	End If
		
	
	
	If afValidate_RemovedHaisouPatternNoUsed = SQL_SUCCESS Then
		rTargetPattern = rTargetPattern & "<table style='color:red;font-weight:bold'>"
		rTargetPattern = rTargetPattern & "<colgroup>"
		rTargetPattern = rTargetPattern & "<col width='46px'>"
		rTargetPattern = rTargetPattern & "<col width='*'>"
		rTargetPattern = rTargetPattern & "</colgroup>"
		If xTempShiireResult = SQL_SUCCESS Then
			For xIdx = 0 To xTempShiireCnt - 1
				rTargetPattern = rTargetPattern & "<tr><td class='right'>" & CStr(xTempShiireTbl(0, xIdx)) & "）　</td><td>" & CStr(xTempShiireTbl(1, xIdx)) & "</td></tr>"
			Next
		End If
		
		rTargetPattern = rTargetPattern & "</table>"
	End If
	
End Function

Function afGetPatternList(ByVal vintHaisouPatternCd, ByVal vstrOptionalHaisouPattern)
'************************************************************************
'*  関数名      : Function afGetPatternList
'*  機能概要    : 配送パターンリストの作成処理
'*  引数        : ByVal vintHaisouPatternCd
'*              : ByVal vstrOptionalHaisouPattern
'*  戻り値      : 配送パターンリスト
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xPatternList()
	Dim xHaisouPatternCd
	
	ReDim Preserve xPatternList(0)
	xPatternList(0) = CStr(vintHaisouPatternCd)
	If vstrOptionalHaisouPattern <> "" Then
		For Each xHaisouPatternCd In Split(vstrOptionalHaisouPattern, ",")
			ReDim Preserve xPatternList(UBound(xPatternList) + 1)
			xPatternList(UBound(xPatternList)) = xHaisouPatternCd
		Next
	End If
	
	afGetPatternList = xPatternList
	
End Function


Function afValidate_Delete(ByVal vTable)
'************************************************************************
'*  関数名      : Function afValidate_Delete
'*  機能概要    : 削除可能チェック
'*  引数        : ByVal vTable : 確認対象テーブル
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xTableName
	Dim xSql
	Dim xParameterList
	
	Select Case vTable
	Case X_CON_TABLE_KIGYOSHOKUZAI
	    xTableName = "[M_企業食材]"
	Case X_CON_TABLE_SHOKUZAI_TENPOTANKA
	    xTableName = "[M_食材店舗単価]"
	Case X_CON_TABLE_SHOKUZAI_CHIKUTANKA
	    xTableName = "[M_食材地区単価]"
	End Select
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM " & xTableName
	xSql = xSql & " WHERE [旧食材ID] = ?"
	xSql = xSql & " OR [新食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	afValidate_Delete = cfIsExistData_Param(xSql, xParameterList, "afValidate_Delete(confirm_vbs.asp)_" & xTableName, apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function



'******
'*----- 名称変換の関数群（DBアクセスあり）
'******

Function afGetTaniName(ByVal vintTaniCd, ByRef rstrTaniName)
'************************************************************************
'*  関数名      : Function afGetTaniName
'*  機能概要    : 単位名称を取得
'*  引数        : ByVal vintTaniCd   : 単位CD(IN)
'*              : ByRef rstrTaniName : 単位名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetTaniName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [単位名称]"
	xSql = xSql & " FROM [M_単位] WITH(NOLOCK)"
	xSql = xSql & " WHERE [単位CD] = ?"
	Call xParameterList.AddNumeric(vintTaniCd, 4, 0)	'単位CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrTaniName, "afGetTaniName(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrTaniName = ""
		afGetTaniName = True
	Case Else
		'SQL_SUCCESS
		afGetTaniName = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetKigyoName(ByVal vlngKigyoCd, ByRef rstrKigyoName)
'************************************************************************
'*  関数名      : Function afGetKigyoName
'*  機能概要    : 企業名称を取得
'*  引数        : ByVal vlngKigyoCd   : 企業CD(IN)
'*              : ByRef rstrKigyoName : 企業名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetKigyoName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [企業略称]"
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
'	xSql = xSql & " AND [M_企業].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrKigyoName, "afGetKigyoName(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrKigyoName = ""
		afGetKigyoName = True
	Case Else
		'SQL_SUCCESS
		afGetKigyoName = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetDaiBunruiName(ByVal vintDaiBunruiCd, ByRef rstrDaiBunruiName)
'************************************************************************
'*  関数名      : Function afGetDaiBunruiName
'*  機能概要    : 大分類名称を取得
'*  引数        : ByVal vintDaiBunruiCd   : 大分類CD(IN)
'*              : ByRef rstrDaiBunruiName : 大分類名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 大分類CDに"0"を指定した場合 ⇒ 大分類名称に"選択無し"をセット
'*  備考        : 指定大分類CDがマスタに存在しない場合 ⇒ 大分類名称に空文字をセット
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 15.2.23   存在しない大分類を指定された場合を検出 by 鈴木 
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetDaiBunruiName = False
	
	'"0"指定時は固定文言を返却
	If CStr(vintDaiBunruiCd) = "0" Then
		rstrDaiBunruiName = "選択無し"
		afGetDaiBunruiName = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [大分類名称]"
	xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [大分類CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintDaiBunruiCd, 4, 0)			'大分類CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrDaiBunruiName, "afGetDaiBunruiName(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		'大分類が存在しない場合は空文字を返却
		rstrDaiBunruiName = ""
		afGetDaiBunruiName = True
	Case Else
		'SQL_SUCCESS
		afGetDaiBunruiName = True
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetChuBunruiName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [中分類名称]"
	xSql = xSql & " FROM [M_中分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [大分類CD] = ?"
	xSql = xSql & " AND [中分類CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintDaiBunruiCd, 4, 0)		'大分類CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vintChuBunruiCd, 4, 0)		'中分類CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrChuBunruiName, "afGetChuBunruiName(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrChuBunruiName = "選択無し"
		afGetChuBunruiName = True
	Case Else
		'SQL_SUCCESS
		afGetChuBunruiName = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetHaisouPatternName(ByVal vlngKigyoCd, ByVal vintHaisouPatternCd, ByRef rstrHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetHaisouPatternName
'*  機能概要    : 仕入先配送パターン名称を取得
'*  引数        : ByVal vlngKigyoCd           : 企業CD(IN)
'*              : ByVal vintHaisouPatternCd   : 配送パターンCD(IN)
'*              : ByRef rstrHaisouPatternName : 配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetHaisouPatternName = False
	
Call csOutputLogDebug("afGetHaisouPatternName(touroku_function_vbs.asp)", "vintHaisouPatternCd=" & vintHaisouPatternCd, apblnConst_DebugMode)
	If vintHaisouPatternCd = 0 Then
		rstrHaisouPatternName = "基本配送"
		afGetHaisouPatternName = True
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
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintHaisouPatternCd, 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrHaisouPatternName, "afGetHaisouPatternName(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrHaisouPatternName = "基本配送"
		afGetHaisouPatternName = True
	Case Else
		'SQL_SUCCESS
		afGetHaisouPatternName = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetOptionalHaisouPatternName(ByVal vlngKigyoCd, ByVal vstrOptionalHaisouPattern, ByRef rstrOptionalHaisouPatternName)
'************************************************************************
'*  関数名      : Function afGetOptionalHaisouPatternName
'*  機能概要    : 追加仕入先配送パターン名称を取得
'*  引数        : ByVal vlngKigyoCd                   : 企業CD(IN)
'*              : ByVal vstrOptionalHaisouPattern     : 追加配送パターン(IN)
'*              : ByRef rstrOptionalHaisouPatternName : 追加配送パターン名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xArray
	Dim xIdx
	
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
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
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
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetOptionalHaisouPatternName(touroku_function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		afGetOptionalHaisouPatternName = True
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To xTempCnt - 1
			If rstrOptionalHaisouPatternName <> "" Then
				rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & ", "
			End If
			rstrOptionalHaisouPatternName = rstrOptionalHaisouPatternName & xTempTbl(0, xIdx)
		Next
		
		afGetOptionalHaisouPatternName = True
	End Select
	Set xParameterList = Nothing
	
End Function


'******
'*----- 変換系の関数群（DBアクセスなし）
'******

Function afFormatDateString(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDateString()
'*  機能概要    : 日付のフォーマット処理（9999/99/99を空白にするだけ）
'*  引数        : ByVal vstrDate : 日付
'*  戻り値      : 日付のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.12.24   新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24   新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24   新規作成 by 森川
'************************************************************************
	afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
End Function


Function afRequestToDateCStr(ByVal vName)
'************************************************************************
'*  関数名      : Function afRequestToDateCStr
'*  機能概要    : vName+サフィックスで取得したRequest値を元に、日付文字列を返却する
'*  引数        : vName:Request名プレフィックス
'*  戻り値      : yyyy/MM/dd形式文字列、または""
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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

Function afConvertTextForHtml(ByVal vstrText)
'************************************************************************
'*  関数名      : Function afConvertTextForHtml()
'*  機能概要    : 改行が入りうる文字列の変換処理
'*  引数        : ByVal vstrText  : 文字列
'*  戻り値      : 変換済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	afConvertTextForHtml = Replace(Replace(cfHtmlEncode(vstrText), vbCrLf, "<br>"), vbLf, "<br>")
End Function

Function afConvertTextForJavaScript(ByVal vstrText)
'************************************************************************
'*  関数名      : Function afConvertTextForJavaScript()
'*  機能概要    : 改行が入りうる文字列の変換処理
'*  引数        : ByVal vstrText  : 文字列
'*  戻り値      : 変換済み文字列
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	afConvertTextForJavaScript = Replace(vstrText, vbCrLf, "\r\n")
End Function

Function afGetShohinInfoManageKubunName(ByVal vintShohinInfoManageKubun)
'************************************************************************
'*  関数名      : Function afGetShohinInfoManageKubunName()
'*  機能概要    : 商品情報管理区分の名称を返却する
'*  引数        : ByVal vintShohinInfoManageKubun : 商品情報管理区分
'*  戻り値      : 商品情報管理区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Select Case vintShohinInfoManageKubun
    Case P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE
        afGetShohinInfoManageKubunName = "対象外"
    Case P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE
        afGetShohinInfoManageKubunName = "対象"
    End Select

End Function

Function afGetRelatedShohinInfoKubunName(ByVal vintRelatedShohinInfoKubun)
'************************************************************************
'*  関数名      : Function afGetShohinInfoManageKubunName()
'*  機能概要    : 関連商品情報の名称を返却する
'*  引数        : ByVal vintRelatedShohinInfoKubun : 関連商品情報（商品情報関連付け区分）
'*  戻り値      : 関連商品情報の名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Select Case vintRelatedShohinInfoKubun
    Case P_CON_RELATED_SHOHIN_INFO_EACH
        afGetRelatedShohinInfoKubunName = "企業毎"
    Case P_CON_RELATED_SHOHIN_INFO_ALL
        afGetRelatedShohinInfoKubunName = "全企業"
    End Select

End Function

Function afGetTenpoTankaTekiyouKubunName(ByVal vintTenpoTankaTekiyouKubun)
'************************************************************************
'*  関数名      : Function afGetTenpoTankaTekiyouKubunName()
'*  機能概要    : 店舗単価適用区分の名称を返却する
'*  引数        : ByVal vintTenpoTankaTekiyouKubun : 店舗単価適用区分
'*  戻り値      : 店舗単価適用区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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

Function afGetTaxKubunName(ByVal vintTaxKubun)
'************************************************************************
'*  関数名      : Function afGetTaxKubunName()
'*  機能概要    : 消費税区分の名称を返却する
'*  引数        : ByVal vintTaxKubun : 消費税区分
'*  戻り値      : 消費税区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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


Function afGetDecimalHacchuName(ByVal vintDecimalHacchu)
'************************************************************************
'*  関数名      : Function afGetDecimalHacchuName()
'*  機能概要    : 小数発注フラグの名称を返却する
'*  引数        : ByVal vintDecimalHacchu : 小数発注フラグ
'*  戻り値      : 小数発注フラグの名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Select Case vintDecimalHacchu
	Case P_CON_DECIMAL_HACCHU_FALSE
		afGetDecimalHacchuName = "しない"
	Case P_CON_DECIMAL_HACCHU_TRUE
		afGetDecimalHacchuName = "する"
	End Select
End Function

Function afCalculateTankaTekiyou(ByVal vcurBaseKingaku, ByVal vcurValue, ByVal vintTankaTekiyouKubun)
'************************************************************************
'*  関数名      : Function afCalculateTankaTekiyou()
'*  機能概要    : 金額計算処理
'*  引数        : ByVal vcurBaseKingaku       : 基準金額
'*              : ByVal vcurValue             : 指定値
'*              : ByVal vintTankaTekiyouKubun : 単価適用区分
'*  戻り値      : 計算結果金額
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Select Case vintTankaTekiyouKubun
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE
		afCalculateTankaTekiyou = vcurBaseKingaku * (100 + vcurValue) / 100
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU
		afCalculateTankaTekiyou = vcurBaseKingaku + vcurValue
	Case P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		afCalculateTankaTekiyou = vcurValue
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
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
	'*  関数名      : Public Property Get IsExistKetaControl
	'*  機能概要    : 企業食材CD桁数区分が「指定あり」か否か
	'*  引数        : 無し
	'*  戻り値      : 企業食材CD桁数区分が「指定あり」の場合True
	'************************************************************************
	Public Property Get IsExistKetaControl()
		IsExistKetaControl = (intKigyoShokuzaiCdKetaKubun = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsExistRangeControl
	'*  機能概要    : 使用コード範囲区分が「指定あり」か否か
	'*  引数        : 無し
	'*  戻り値      : 使用コード範囲区分が「指定あり」の場合True
	'************************************************************************
	Public Property Get IsExistRangeControl()
		IsExistRangeControl = (intCodeRangeKubun = 2)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsRegistKigyoOnly
	'*  機能概要    : 新規登録が企業のみか否か
	'*  引数        : 無し
	'*  戻り値      : 新規登録が企業のみの場合True
	'************************************************************************
	Public Property Get IsRegistKigyoOnly()
		IsRegistKigyoOnly = (intRegistAuthority = 1)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsUpdateKigyoOnly
	'*  機能概要    : 商品情報管理区分の更新権限が企業のみか否か
	'*  引数        : 無し
	'*  戻り値      : 更新が企業のみの場合True
	'************************************************************************
	Public Property Get IsUpdateKigyoOnly()
		IsUpdateKigyoOnly = (intUpdateAuthority = 1)
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get IsShohinInfoKanriUpdateKigyoOnly
	'*  機能概要    : 商品情報管理区分の更新権限が企業のみか否か
	'*  引数        : 無し
	'*  戻り値      : 更新が企業のみの場合True
	'************************************************************************
	Public Property Get IsShohinInfoKanriUpdateKigyoOnly()
		IsShohinInfoKanriUpdateKigyoOnly = (intShohinInfoKanriUpdateAuthority = 1)
	End Property

End Class
%>