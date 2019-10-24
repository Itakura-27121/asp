<!-- function_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : function_html.asp
'*  機能概要    : default_html.aspから６画面で共通に使用する関数を分離
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.1.13  共通セレクトの空白チェックで配送ﾊﾟﾀｰﾝが初期化される不具合対応 by 森川
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="idResultMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml_Black(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml_Black
'*  機能概要    : メッセージ表示HTMLを出力(基本文字色が黒)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessageBlack" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_OptionalHaisouPatternLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_OptionalHaisouPatternLayer
'*  機能概要    : 追加配送パターン設定レイヤ表示HTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
<div id="idOptionalHaisouPatternLayer" class="PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">追加配送パターン設定</div>
		</div>
	</div>
	<div id="idOptionalHaisouPatternLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
End Sub

Sub asCreateHtml_ModuleCommonHidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ModuleCommonHidden()
'*  機能概要    : モジュール共通引継用hidden項目のHTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
%>
	<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="<% = aplngKigyoCd %>" />
	<input type="hidden" name="hidShokuzaiId" id="hidShokuzaiId" value="<% = aplngShokuzaiId %>" />
	<input type="hidden" name="hidTankaFlg" id="hidTankaFlg" value="<% = apintTankaFlg %>" />
	<input type="hidden" name="hidShokuzaiStatus" id="hidShokuzaiStatus" value="<% = apintShokuzaiStatus %>" />
	<input type="hidden" name="hidReadOnly" id="hidReadOnly" value="<% = apintReadOnly %>" />
	<input type="hidden" name="hidDataMode" id="hidDataMode" value="<% = apintDataMode %>" />
	<input type="hidden" name="hidDefaultDataMode" id="hidDefaultDataMode" value="<% = apintDefaultDataMode %>" />
	<input type="hidden" name="hidKigyoShokuzaiCd" id="hidKigyoShokuzaiCd" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidKigyoShokuzaiCdPrefix" id="hidKigyoShokuzaiCdPrefix" value="<% = apstrKigyoShokuzaiCdPrefix %>" />
	<input type="hidden" name="hidKigyoShokuzaiCdSuffix" id="hidKigyoShokuzaiCdSuffix" value="<% = apstrKigyoShokuzaiCdSuffix %>" />
	<input type="hidden" name="hidShokuzaiOyaCd" id="hidShokuzaiOyaCd" value="<% = apstrShokuzaiOyaCd %>" />
	<input type="hidden" name="hidOldKigyoShokuzaiName" id="hidOldKigyoShokuzaiName" value="<% = apstrOldKigyoShokuzaiName %>" />
	<input type="hidden" name="hidKigyoShokuzaiName" id="hidKigyoShokuzaiName" value="<% = apstrKigyoShokuzaiName %>" />
	<input type="hidden" name="hidOldKigyoShokuzaiKanaName" id="hidOldKigyoShokuzaiKanaName" value="<% = apstrOldKigyoShokuzaiKanaName %>" />
	<input type="hidden" name="hidKigyoShokuzaiKanaName" id="hidKigyoShokuzaiKanaName" value="<% = apstrKigyoShokuzaiKanaName %>" />
	<input type="hidden" name="hidHanseihinKubun" id="hidHanseihinKubun" value="<% = apintHanseihinKubun %>" />
	<input type="hidden" name="hidUsableDateFrom" id="hidUsableDateFrom" value="<% = apstrUsableDateFrom %>" />
	<input type="hidden" name="hidUsableDateTo" id="hidUsableDateTo" value="<% = apstrUsableDateTo %>" />
	<input type="hidden" name="hidDaiBunruiCd" id="hidDaiBunruiCd" value="<% = apintDaiBunruiCd %>" />
	<input type="hidden" name="hidChuBunruiCd" id="hidChuBunruiCd" value="<% = apintChuBunruiCd %>" />
	<input type="hidden" name="hidShiireKubun" id="hidShiireKubun" value="<% = apintShiireKubun %>" />
	<input type="hidden" name="hidKeihiKubun" id="hidKeihiKubun" value="<% = apintKeihiKubun %>" />
	<input type="hidden" name="hidShohinInfoKanriKubun" id="hidShohinInfoKanriKubun" value="<% = apintShohinInfoKanriKubun %>" />
	<input type="hidden" name="hidTanabanCd" id="hidTanabanCd" value="<% = apintTanabanCd %>" />
	<input type="hidden" name="hidShohinKubun" id="hidShohinKubun" value="<% = apintShohinKubun %>" />
	<input type="hidden" name="hidJishaKanriKoumoku" id="hidJishaKanriKoumoku" value="<% = apstrJishaKanriKoumoku %>" />
	<input type="hidden" name="hidLossKanriTaishoKubun" id="hidLossKanriTaishoKubun" value="<% = apintLossKanriTaishoKubun %>" />
    <input type="hidden" name="hidKowakeTaishoKubun" id="hidKowakeTaishoKubun" value="<% = apintKowakeTaishoKubun %>" />
	<input type="hidden" name="hidShiiresakiCd" id="hidShiiresakiCd" value="<% = aplngShiiresakiCd %>" />
	<input type="hidden" name="hidGyoshaShokuzaiCd" id="hidGyoshaShokuzaiCd" value="<% = apstrGyoshaShokuzaiCd %>" />
	<input type="hidden" name="hidGyoshaShokuzaiName" id="hidGyoshaShokuzaiName" value="<% = apstrGyoshaShokuzaiName %>" />
	<input type="hidden" name="hidGyoshaShokuzaiKanaName" id="hidGyoshaShokuzaiKanaName" value="<% = apstrGyoshaShokuzaiKanaName %>" />
	<input type="hidden" name="hidKikakuName" id="hidKikakuName" value="<% = apstrKikakuName %>" />
	<input type="hidden" name="hidKikakuKanaName" id="hidKikakuKanaName" value="<% = apstrKikakuKanaName %>" />
	<input type="hidden" name="hidHaisouPatternCd" id="hidHaisouPatternCd" value="<% = apintHaisouPatternCd %>" />
	<input type="hidden" name="hidOptionalHaisouPattern" id="hidOptionalHaisouPattern" value="<% = apstrOptionalHaisouPattern %>" />
	<input type="hidden" name="hidOldHaisouPatternCd" id="hidOldHaisouPatternCd" value="<% = apintOldHaisouPatternCd %>" />
	<input type="hidden" name="hidOldOptionalHaisouPattern" id="hidOldOptionalHaisouPattern" value="<% = apstrOldOptionalHaisouPattern %>" />
	
	<input type="hidden" name="hidModifyData" id="hidModifyData" value="<% = cfIIf(apblnModifyData, 1, 0) %>" />
	<input type="hidden" name="hidTankaTani" id="hidTankaTani" value="<% = apintTankaTani %>" />
	<input type="hidden" name="hidDecimalHacchu" id="hidDecimalHacchu" value="<% = apintDecimalHacchu %>" />
	<input type="hidden" name="hidTaxKubun" id="hidTaxKubun" value="<% = apintTaxKubun %>" />
	<input type="hidden" name="hidHacchuKubun" id="hidHacchuKubun" value="<% = apintHacchuKubun %>" />
	<input type="hidden" name="hidButsuryuKubun" id="hidButsuryuKubun" value="<% = apintButsuryuKubun %>" />
	<input type="hidden" name="hidShokuchiKubun" id="hidShokuchiKubun" value="<% = apintShokuchiKubun %>" />
	<input type="hidden" name="hidSoubahinKubun" id="hidSoubahinKubun" value="<% = apintSoubahinKubun %>" />
	<input type="hidden" name="hidShiiresakiHacchuKubun" id="hidShiiresakiHacchuKubun" value="<% = apintShiiresakiHacchuKubun %>" />
	<input type="hidden" name="hidGyoshaIninFlg" id="hidGyoshaIninFlg" value="<% = apintGyoshaIninFlg %>" />
	<input type="hidden" name="hidNewHanseihinBeginDate" id="hidNewHanseihinBeginDate" value="<% = apstrNewHanseihinBeginDate %>" />
	<input type="hidden" name="hidOldHanseihinGenka" id="hidOldHanseihinGenka" value="<% = apcurOldHanseihinGenka %>" />
	<input type="hidden" name="hidNewHanseihinGenka" id="hidNewHanseihinGenka" value="<% = apcurNewHanseihinGenka %>" />
	<input type="hidden" name="hidHanseihinUsableBeginDateFrom" id="hidHanseihinUsableBeginDateFrom" value="<% = apstrHanseihinUsableBeginDateFrom %>" />
	<input type="hidden" name="hidHanseihinUsableBeginDateTo" id="hidHanseihinUsableBeginDateTo" value="<% = apstrHanseihinUsableBeginDateTo %>" />
	<input type="hidden" name="hidWorkCreateDate" id="hidWorkCreateDate" value="<% = apstrWorkCreateDate %>" />
	<input type="hidden" name="hidShiyouShokuzaiSetteiKubun" id="hidShiyouShokuzaiSetteiKubun" value="<% = apintShiyouShokuzaiSetteiKubun %>" />
	<input type="hidden" name="hidChouriTani" id="hidChouriTani" value="<% = apintChouriTani %>" />
	<input type="hidden" name="hidChouriRate" id="hidChouriRate" value="<% = apcurChouriRate %>" />
	<input type="hidden" name="hidHaikiRate" id="hidHaikiRate" value="<% = apcurHaikiRate %>" />
	<input type="hidden" name="hidHaisouKubun" id="hidHaisouKubun" value="<% = apintHaisouKubun %>" />
	<input type="hidden" name="hidHaisouBumon" id="hidHaisouBumon" value="<% = apintHaisouBumonIdx %>" />
	<input type="hidden" name="hidHonbuHaisouPatternCd" id="hidHonbuHaisouPatternCd" value="<% = apintHonbuHaisouPatternCd %>" />
	<input type="hidden" name="hidHonbuOptionalHaisouPattern" id="hidHonbuOptionalHaisouPattern" value="<% = apstrHonbuOptionalHaisouPattern %>" />
	<input type="hidden" name="hidOldHonbuHaisouPatternCd" id="hidOldHonbuHaisouPatternCd" value="<% = apintOldHonbuHaisouPatternCd %>" />
	<input type="hidden" name="hidOldHonbuOptionalHaisouPattern" id="hidOldHonbuOptionalHaisouPattern" value="<% = apstrOldHonbuOptionalHaisouPattern %>" />
	<input type="hidden" name="hidHonbuHacchuTani" id="hidHonbuHacchuTani" value="<% = apintHonbuHacchuTani %>" />
	<input type="hidden" name="hidHonbuHacchuIrisu" id="hidHonbuHacchuIrisu" value="<% = apcurHonbuHacchuIrisu %>" />
	<input type="hidden" name="hidHonbuZaikoTani" id="hidHonbuZaikoTani" value="<% = apintHonbuZaikoTani %>" />
	<input type="hidden" name="hidNewFurikaeTankaBeginDate" id="hidNewFurikaeTankaBeginDate" value="<% = apstrNewFurikaeTankaBeginDate %>" />
	<input type="hidden" name="hidOldFurikaeTanka" id="hidOldFurikaeTanka" value="<% = apcurOldFurikaeTanka %>" />
	<input type="hidden" name="hidOldFurikaeTankaTekiyouKubun" id="hidOldFurikaeTankaTekiyouKubun" value="<% = apintOldFurikaeTankaTekiyouKubun %>" />
	<input type="hidden" name="hidNewFurikaeTanka" id="hidNewFurikaeTanka" value="<% = apcurNewFurikaeTanka %>" />
	<input type="hidden" name="hidNewFurikaeTankaTekiyouKubun" id="hidNewFurikaeTankaTekiyouKubun" value="<% = apintNewFurikaeTankaTekiyouKubun %>" />
	
	<input type="hidden" name="hidCurrent_KigyoShokuzaiName" id="hidCurrent_KigyoShokuzaiName" value="<% = apstrCurrent_KigyoShokuzaiName %>" />
	<input type="hidden" name="hidCurrent_KigyoShokuzaiKanaName" id="hidCurrent_KigyoShokuzaiKanaName" value="<% = apstrCurrent_KigyoShokuzaiKanaName %>" />
	<input type="hidden" name="hidCurrent_UsableDateFrom" id="hidCurrent_UsableDateFrom" value="<% = apstrCurrent_UsableDateFrom %>" />
	<input type="hidden" name="hidCurrent_UsableDateTo" id="hidCurrent_UsableDateTo" value="<% = apstrCurrent_UsableDateTo %>" />
	<input type="hidden" name="hidCurrent_DaiBunruiCd" id="hidCurrent_DaiBunruiCd" value="<% = apintCurrent_DaiBunruiCd %>" />
	<input type="hidden" name="hidCurrent_ChuBunruiCd" id="hidCurrent_ChuBunruiCd" value="<% = apintCurrent_ChuBunruiCd %>" />
	<input type="hidden" name="hidCurrent_TankaTani" id="hidCurrent_TankaTani" value="<% = apintCurrent_TankaTani %>" />
	<input type="hidden" name="hidCurrent_DecimalHacchu" id="hidCurrent_DecimalHacchu" value="<% = apintCurrent_DecimalHacchu %>" />
	<input type="hidden" name="hidCurrent_TaxKubun" id="hidCurrent_TaxKubun" value="<% = apintCurrent_TaxKubun %>" />
	<input type="hidden" name="hidCurrent_HacchuKubun" id="hidCurrent_HacchuKubun" value="<% = apintCurrent_HacchuKubun %>" />
	<input type="hidden" name="hidCurrent_ButsuryuKubun" id="hidCurrent_ButsuryuKubun" value="<% = apintCurrent_ButsuryuKubun %>" />
	<input type="hidden" name="hidCurrent_ShokuchiKubun" id="hidCurrent_ShokuchiKubun" value="<% = apintCurrent_ShokuchiKubun %>" />
	<input type="hidden" name="hidCurrent_SoubahinKubun" id="hidCurrent_SoubahinKubun" value="<% = apintCurrent_SoubahinKubun %>" />
	
	<input type="hidden" name="hidReflectTanka" id="hidReflectTanka" value="<% = cfIIf(apblnReflectTanka, 1, 0) %>" />
	<input type="hidden" name="hidOldHonbuBaika" id="hidOldHonbuBaika" value="<% = apcurOldHonbuBaika %>" />
	<input type="hidden" name="hidOldTenpoBaika" id="hidOldTenpoBaika" value="<% = apcurOldTenpoBaika %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun" id="hidOldTenpoTankaTekiyouKubun" value="<% = apintOldTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidNewTankaBeginDate" id="hidNewTankaBeginDate" value="<% = apstrNewTankaBeginDate %>" />
	<input type="hidden" name="hidOld_NewTankaBeginDate" id="hidOld_NewTankaBeginDate" value="<% = apstrOld_NewTankaBeginDate %>" />
	<input type="hidden" name="hidNewHonbuBaika" id="hidNewHonbuBaika" value="<% = apcurNewHonbuBaika %>" />
	<input type="hidden" name="hidNewTenpoBaika" id="hidNewTenpoBaika" value="<% = apcurNewTenpoBaika %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun" id="hidNewTenpoTankaTekiyouKubun" value="<% = apintNewTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidHacchuTani" id="hidHacchuTani" value="<% = apintHacchuTani %>" />
	<input type="hidden" name="hidHacchuIrisu" id="hidHacchuIrisu" value="<% = apcurHacchuIrisu %>" />
	<input type="hidden" name="hidShokuzaiBikou" id="hidShokuzaiBikou" value="<% = apstrShokuzaiBikou %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika" id="hidPrevOldHonbuBaika" value="<% = apcurPrevOldHonbuBaika %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika" id="hidPrevOldTenpoBaika" value="<% = apcurPrevOldTenpoBaika %>" />
	<input type="hidden" name="hidPrevNewTankaBeginDate" id="hidPrevNewTankaBeginDate" value="<% = apstrPrevNewTankaBeginDate %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika" id="hidPrevNewHonbuBaika" value="<% = apcurPrevNewHonbuBaika %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika" id="hidPrevNewTenpoBaika" value="<% = apcurPrevNewTenpoBaika %>" />
	<input type="hidden" name="hidEnableTanka_2" id="hidEnableTanka_2" value="<% = cfIIf(apblnEnableTanka_2, 1, 0) %>" />
	<input type="hidden" name="hidReflectTanka_2" id="hidReflectTanka_2" value="<% = cfIIf(apblnReflectTanka_2, 1, 0) %>" />
	<input type="hidden" name="hidOldHonbuBaika_2" id="hidOldHonbuBaika_2" value="<% = apcurOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidOldTenpoBaika_2" id="hidOldTenpoBaika_2" value="<% = apcurOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun_2" id="hidOldTenpoTankaTekiyouKubun_2" value="<% = apintOldTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidNewHonbuBaika_2" id="hidNewHonbuBaika_2" value="<% = apcurNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidNewTenpoBaika_2" id="hidNewTenpoBaika_2" value="<% = apcurNewTenpoBaika_2 %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun_2" id="hidNewTenpoTankaTekiyouKubun_2" value="<% = apintNewTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidHacchuTani_2" id="hidHacchuTani_2" value="<% = apintHacchuTani_2 %>" />
	<input type="hidden" name="hidHacchuIrisu_2" id="hidHacchuIrisu_2" value="<% = apcurHacchuIrisu_2 %>" />
	<input type="hidden" name="hidShokuzaiBikou_2" id="hidShokuzaiBikou_2" value="<% = apstrShokuzaiBikou_2 %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika_2" id="hidPrevOldHonbuBaika_2" value="<% = apcurPrevOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika_2" id="hidPrevOldTenpoBaika_2" value="<% = apcurPrevOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika_2" id="hidPrevNewHonbuBaika_2" value="<% = apcurPrevNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika_2" id="hidPrevNewTenpoBaika_2" value="<% = apcurPrevNewTenpoBaika_2 %>" />
	<input type="hidden" name="hidEnableTanka_3" id="hidEnableTanka_3" value="<% = cfIIf(apblnEnableTanka_3, 1, 0) %>" />
	<input type="hidden" name="hidReflectTanka_3" id="hidReflectTanka_3" value="<% = cfIIf(apblnReflectTanka_3, 1, 0) %>" />
	<input type="hidden" name="hidOldHonbuBaika_3" id="hidOldHonbuBaika_3" value="<% = apcurOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidOldTenpoBaika_3" id="hidOldTenpoBaika_3" value="<% = apcurOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun_3" id="hidOldTenpoTankaTekiyouKubun_3" value="<% = apintOldTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidNewHonbuBaika_3" id="hidNewHonbuBaika_3" value="<% = apcurNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidNewTenpoBaika_3" id="hidNewTenpoBaika_3" value="<% = apcurNewTenpoBaika_3 %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun_3" id="hidNewTenpoTankaTekiyouKubun_3" value="<% = apintNewTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidHacchuTani_3" id="hidHacchuTani_3" value="<% = apintHacchuTani_3 %>" />
	<input type="hidden" name="hidHacchuIrisu_3" id="hidHacchuIrisu_3" value="<% = apcurHacchuIrisu_3 %>" />
	<input type="hidden" name="hidShokuzaiBikou_3" id="hidShokuzaiBikou_3" value="<% = apstrShokuzaiBikou_3 %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika_3" id="hidPrevOldHonbuBaika_3" value="<% = apcurPrevOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika_3" id="hidPrevOldTenpoBaika_3" value="<% = apcurPrevOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika_3" id="hidPrevNewHonbuBaika_3" value="<% = apcurPrevNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika_3" id="hidPrevNewTenpoBaika_3" value="<% = apcurPrevNewTenpoBaika_3 %>" />
	<input type="hidden" name="hidExistNewForReflect" id="hidExistNewForReflect" value="<% = cfIIf(apblnExistNewForReflect, 1, 0) %>" />
	
	<input type="hidden" name="hidCurrent_OldHonbuBaika" id="hidCurrent_OldHonbuBaika" value="<% = apcurCurrent_OldHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika" id="hidCurrent_OldTenpoBaika" value="<% = apcurCurrent_OldTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun" id="hidCurrent_OldTenpoTankaTekiyouKubun" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidCurrent_NewTankaBeginDate" id="hidCurrent_NewTankaBeginDate" value="<% = apstrCurrent_NewTankaBeginDate %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika" id="hidCurrent_NewHonbuBaika" value="<% = apcurCurrent_NewHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika" id="hidCurrent_NewTenpoBaika" value="<% = apcurCurrent_NewTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun" id="hidCurrent_NewTenpoTankaTekiyouKubun" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidCurrent_HacchuTani" id="hidCurrent_HacchuTani" value="<% = apintCurrent_HacchuTani %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu" id="hidCurrent_HacchuIrisu" value="<% = apcurCurrent_HacchuIrisu %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou" id="hidCurrent_ShokuzaiBikou" value="<% = apstrCurrent_ShokuzaiBikou %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika" id="hidCurrent_PrevOldHonbuBaika" value="<% = apcurCurrent_PrevOldHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika" id="hidCurrent_PrevOldTenpoBaika" value="<% = apcurCurrent_PrevOldTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_PrevNewTankaBeginDate" id="hidCurrent_PrevNewTankaBeginDate" value="<% = apstrCurrent_PrevNewTankaBeginDate %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika" id="hidCurrent_PrevNewHonbuBaika" value="<% = apcurCurrent_PrevNewHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika" id="hidCurrent_PrevNewTenpoBaika" value="<% = apcurCurrent_PrevNewTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_OldHonbuBaika_2" id="hidCurrent_OldHonbuBaika_2" value="<% = apcurCurrent_OldHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika_2" id="hidCurrent_OldTenpoBaika_2" value="<% = apcurCurrent_OldTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun_2" id="hidCurrent_OldTenpoTankaTekiyouKubun_2" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika_2" id="hidCurrent_NewHonbuBaika_2" value="<% = apcurCurrent_NewHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika_2" id="hidCurrent_NewTenpoBaika_2" value="<% = apcurCurrent_NewTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun_2" id="hidCurrent_NewTenpoTankaTekiyouKubun_2" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidCurrent_HacchuTani_2" id="hidCurrent_HacchuTani_2" value="<% = apintCurrent_HacchuTani_2 %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu_2" id="hidCurrent_HacchuIrisu_2" value="<% = apcurCurrent_HacchuIrisu_2 %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou_2" id="hidCurrent_ShokuzaiBikou_2" value="<% = apstrCurrent_ShokuzaiBikou_2 %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika_2" id="hidCurrent_PrevOldHonbuBaika_2" value="<% = apcurCurrent_PrevOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika_2" id="hidCurrent_PrevOldTenpoBaika_2" value="<% = apcurCurrent_PrevOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika_2" id="hidCurrent_PrevNewHonbuBaika_2" value="<% = apcurCurrent_PrevNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika_2" id="hidCurrent_PrevNewTenpoBaika_2" value="<% = apcurCurrent_PrevNewTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_OldHonbuBaika_3" id="hidCurrent_OldHonbuBaika_3" value="<% = apcurCurrent_OldHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika_3" id="hidCurrent_OldTenpoBaika_3" value="<% = apcurCurrent_OldTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun_3" id="hidCurrent_OldTenpoTankaTekiyouKubun_3" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika_3" id="hidCurrent_NewHonbuBaika_3" value="<% = apcurCurrent_NewHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika_3" id="hidCurrent_NewTenpoBaika_3" value="<% = apcurCurrent_NewTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun_3" id="hidCurrent_NewTenpoTankaTekiyouKubun_3" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidCurrent_HacchuTani_3" id="hidCurrent_HacchuTani_3" value="<% = apintCurrent_HacchuTani_3 %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu_3" id="hidCurrent_HacchuIrisu_3" value="<% = apcurCurrent_HacchuIrisu_3 %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou_3" id="hidCurrent_ShokuzaiBikou_3" value="<% = apstrCurrent_ShokuzaiBikou_3 %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika_3" id="hidCurrent_PrevOldHonbuBaika_3" value="<% = apcurCurrent_PrevOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika_3" id="hidCurrent_PrevOldTenpoBaika_3" value="<% = apcurCurrent_PrevOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika_3" id="hidCurrent_PrevNewHonbuBaika_3" value="<% = apcurCurrent_PrevNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika_3" id="hidCurrent_PrevNewTenpoBaika_3" value="<% = apcurCurrent_PrevNewTenpoBaika_3 %>" />
	
	<input type="hidden" name="hidForPrevOldHonbuBaika" id="hidForPrevOldHonbuBaika" value="<% = apcurForPrevOldHonbuBaika %>" />
	<input type="hidden" name="hidForPrevOldTenpoBaika" id="hidForPrevOldTenpoBaika" value="<% = apcurForPrevOldTenpoBaika %>" />
	<input type="hidden" name="hidForPrevNewTankaBeginDate" id="hidForPrevNewTankaBeginDate" value="<% = apstrForPrevNewTankaBeginDate %>" />
	<input type="hidden" name="hidForPrevNewHonbuBaika" id="hidForPrevNewHonbuBaika" value="<% = apcurForPrevNewHonbuBaika %>" />
	<input type="hidden" name="hidForPrevNewTenpoBaika" id="hidForPrevNewTenpoBaika" value="<% = apcurForPrevNewTenpoBaika %>" />
	<input type="hidden" name="hidForPrevOldHonbuBaika_2" id="hidForPrevOldHonbuBaika_2" value="<% = apcurForPrevOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidForPrevOldTenpoBaika_2" id="hidForPrevOldTenpoBaika_2" value="<% = apcurForPrevOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidForPrevNewHonbuBaika_2" id="hidForPrevNewHonbuBaika_2" value="<% = apcurForPrevNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidForPrevNewTenpoBaika_2" id="hidForPrevNewTenpoBaika_2" value="<% = apcurForPrevNewTenpoBaika_2 %>" />
	<input type="hidden" name="hidForPrevOldHonbuBaika_3" id="hidForPrevOldHonbuBaika_3" value="<% = apcurForPrevOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidForPrevOldTenpoBaika_3" id="hidForPrevOldTenpoBaika_3" value="<% = apcurForPrevOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidForPrevNewHonbuBaika_3" id="hidForPrevNewHonbuBaika_3" value="<% = apcurForPrevNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidForPrevNewTenpoBaika_3" id="hidForPrevNewTenpoBaika_3" value="<% = apcurForPrevNewTenpoBaika_3 %>" />
	
	<input type="hidden" name="hidEnableReflectTanka" id="hidEnableReflectTanka" value="<% = cfIIf(apblnEnableReflectTanka, 1, 0) %>" />
	
	<% If apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then %>
	<input type="hidden" name="hidFdbMakerCd" value="<% = Request("hidFdbMakerCd") %>">
	<input type="hidden" name="hidFdbMakerPrivateCd" value="<% = Request("hidFdbMakerPrivateCd") %>">
	<input type="hidden" name="hidFdbCommonShohinCd" value="<% = Request("hidFdbCommonShohinCd") %>">
	<input type="hidden" name="hidFdbMakerName" value="<% = Request("hidFdbMakerName") %>">
	<input type="hidden" name="hidFdbShohinName" value="<% = Request("hidFdbShohinName") %>">
	<input type="hidden" name="hidFdbShohinNameKana" value="<% = Request("hidFdbShohinNameKana") %>">
	<input type="hidden" name="hidFDBFLG" value="<% = Request("hidFDBFLG") %>">
	<input type="hidden" name="hidTBLFLG" value="<% = Request("hidTBLFLG") %>">
	<% End If %>
	<input type="hidden" name="hidCheckDataList" id="hidCheckDataList" />
<%
End Sub

Sub asCreateHtml_RuleInfomation()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RuleInfomation()
'*  機能概要    : ルール情報のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
	<% = afConvertTextForHtml(apRegistRule.strShokuzaiNamingRule) %>
	<input type="hidden" id="hidRegistRule_ShokuzaiNamingRule" value="<% = apRegistRule.strShokuzaiNamingRule %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdKetaKubun" value="<% = apRegistRule.intKigyoShokuzaiCdKetaKubun %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdLength" value="<% = apRegistRule.KigyoShokuzaiCdLength %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdPrefix" value="<% = apRegistRule.KigyoShokuzaiCdPrefix %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdPrefixLength" value="<% = apRegistRule.KigyoShokuzaiCdPrefixLength %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdSuffixLength" value="<% = apRegistRule.KigyoShokuzaiCdSuffixLength %>" />

	<input type="hidden" id="hidRegistRule_CodeRangeKubun" value="<% = apRegistRule.intCodeRangeKubun %>" />
	<input type="hidden" id="hidRegistRule_CodeRangeFrom" value="<% = apRegistRule.strCodeRangeFrom %>" />
	<input type="hidden" id="hidRegistRule_CodeRangeTo" value="<% = apRegistRule.strCodeRangeTo %>" />

	<input type="hidden" id="hidRegistRule_IsAutoNumber" value="<% = apRegistRule.IsAutoNumber %>" />
	<input type="hidden" id="hidRegistRule_IsAutoNumberGyoshaShokuzaiCd" value="<% = apRegistRule.IsAutoNumberGyoshaShokuzaiCd %>" />
	<input type="hidden" id="hidRegistRule_IsRegistShiiresakiOnly" value="<% = apRegistRule.IsRegistShiiresakiOnly %>" />
	<input type="hidden" id="hidRegistRule_IsUpdateShiiresakiOnly" value="<% = apRegistRule.IsUpdateShiiresakiOnly %>" />
	<input type="hidden" id="hidEnableKikaku" value="<% = apblnEnableKikaku %>" />
	<input type="hidden" id="hidUseNKaKubun" value="<% = apblnUseNKaKubun %>" />
	<input type="hidden" id="hidForceReflectTenpoTankaKubun" value="<% = apintForceReflectTenpoTankaKubun %>" />
<%
End Sub

'******
'*----- 明細タブ作成の関数群
'******

Sub asCreateHtml_TableCell_MainTab(ByVal vKey, ByVal vHtmlType, ByVal vColSpan)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableCell_MainTab()
'*  機能概要    : 基本設定タブのテーブルセルのHTMLを出力する
'*  引数        : ByVal vKey      : 項目指定用キー
'*              : ByVal vHtmlType : P_CON_HTML_TYPE_READ_ONLY…参照専用（ラベル表示）
'*              :                 : P_CON_HTML_TYPE_EDITABLE_ONLY…編集専用
'*              :                 : P_CON_HTML_TYPE_READ_EDITABLE…初期表示ラベル、データ修正押下で編集可に
'*              : ByVal vColSpan  : colspan用の値
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14. 5.30 名称等をゴシックに変更 by 佐藤
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.1.13  共通セレクトの空白チェックで配送ﾊﾟﾀｰﾝが初期化される不具合対応 by 森川
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
Dim xHtmlType
Dim xId
Dim xIdImg
Dim xValue
Dim xName
Dim xClass
Dim xRequired
Dim xResult
Dim xTekiyouKubun
Dim xIdResult
Dim xIdTekiyouKubun
Dim xIdYear
Dim xIdMonth
Dim xIdDate
	If apintReadOnly = 1 Then
		xHtmlType = P_CON_HTML_TYPE_READ_ONLY
	Else
		xHtmlType = vHtmlType
	End If
	Select Case vKey
	Case "KigyoShokuzaiCd"
		'*-- 企業食材コード
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idKigyoShokuzaiCd"><% = apstrKigyoShokuzaiCd %></span>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idKigyoShokuzaiCdPrefix"></span>
				<input type="text" id="txtKigyoShokuzaiCdSuffix" name="txtKigyoShokuzaiCdSuffix" value="<% = apstrKigyoShokuzaiCdSuffix %>"
				 maxlength="13"
				 class="txtNum13 nodisp"
				 style="text-align: left;" />
				<img id="imgKigyoShokuzaiCdRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				<img id="imgKigyoShokuzaiCdRegStatusCheck" class="nodisp img_button KigyoShokuzaiSearch"  alt="登録状況を確認する" title="登録状況を確認する" src="<% = G_CON_IMG_BTN_REG_STATUS_CHECK %>" />
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_LayerTop" value="100">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_LayerLeft" value="20">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_StartUpFlg" value="0">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_KigyoShokuzaiCode" value="txtKigyoShokuzaiCdSuffix">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_KigyoShokuzaiName" value="txtKigyoShokuzaiName">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_Kikaku" value="txtKikakuName">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_DaiBunruiSelect" value="idDaiBunruiSelector">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_ChuBunruiSelect" value="idChuBunruiSelector">
	            <input type="hidden" id="imgKigyoShokuzaiCdRegStatusCheck_Id_KigyoShokuzaiCdPrefix" value="idKigyoShokuzaiCdPrefix">
			</td>
			<%
		End Select
	Case "ShokuzaiOyaCd"
		'*-- 食材親コード
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field cell_ShokuzaiOyaCd" colspan="<% = vColSpan %>">
				<% = apstrShokuzaiOyaCd %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field cell_ShokuzaiOyaCd" colspan="<% = vColSpan %>">
				<input type="text" id="txtShokuzaiOyaCd" name="txtShokuzaiOyaCd" value="<% = apstrShokuzaiOyaCd %>"
				 maxlength="13"
				 class="txtNum13"
				 style="text-align: left;" />
			</td>
			<td class="cell_field cell_ShokuzaiOyaCdHide nodisp">&nbsp</td>
			<td class="cell_field cell_ShokuzaiOyaCdHide nodisp">&nbsp</td>
			<%
		End Select
	Case "KigyoShokuzaiName"
		'*-- 企業食材名称
		If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode <> DATA_INS_INS Then
			xClass = afGetCellFieldClass(vKey, apstrKigyoShokuzaiName, apstrOldKigyoShokuzaiName)
		Else
			xClass = afGetCellFieldClass(vKey, apstrKigyoShokuzaiName, apstrKigyoShokuzaiName)
		End If
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = apstrKigyoShokuzaiName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtKigyoShokuzaiName" name="txtKigyoShokuzaiName" value="<% = apstrKigyoShokuzaiName %>" maxlength="50" 
				    style="width: 370px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角25文字まで)
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "KigyoShokuzaiKanaName"
		'*-- 企業食材ｶﾅ名称
		If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode <> DATA_INS_INS Then
			xClass = afGetCellFieldClass(vKey, apstrKigyoShokuzaiKanaName, apstrOldKigyoShokuzaiKanaName)
		Else
			xClass = afGetCellFieldClass(vKey, apstrKigyoShokuzaiKanaName, apstrKigyoShokuzaiKanaName)
		End If
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = apstrKigyoShokuzaiKanaName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtKigyoShokuzaiKanaName" name="txtKigyoShokuzaiKanaName" value="<% = apstrKigyoShokuzaiKanaName %>" maxlength="50" 
				    style="width: 250px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角30文字まで)
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "HanseihinKubun"
		'*-- 半製品区分
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="lblHanseihinKubunName"><% = afGetHanseihinKubunName(apintHanseihinKubun) %></span>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% If apintShiiresakiCnt > 0 Then %>
				<select id="selHanseihinKubun" name="selHanseihinKubun" style="width: 160px">
					<option value="<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>" <% = cfCompareToSelected(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_SHOKUZAI) %>>食材</option>
					<option value="<% = P_CON_HANSEIHIN_KUBUN_HANSEIHIN %>" <% = cfCompareToSelected(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_HANSEIHIN) %>>半製品</option>
				</select>
				<% Else %>
				<select id="selHanseihinKubun" name="selHanseihinKubun" class="nodisp" style="width: 160px">
					<option value="<% = P_CON_HANSEIHIN_KUBUN_HANSEIHIN %>" <% = cfCompareToSelected(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_HANSEIHIN) %>>半製品</option>
				</select>
				<span id="lblHanseihinKubunName"><% = afGetHanseihinKubunName(apintHanseihinKubun) %></span>
				<% End If %>
			</td>
			<%
		End Select
	Case "UsableDateFrom"
		'*-- 取扱開始日
		xClass = afGetCellFieldClass(vKey, apstrUsableDateFrom, apstrCurrent_UsableDateFrom)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = afFormatDateString(apstrUsableDateFrom) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtUsableDateFrom_Y" name="txtUsableDateFrom_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateFrom)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selUsableDateFrom_M" name="selUsableDateFrom_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateFrom)), "") %>
				</select>
				月
				<select id="selUsableDateFrom_D" name="selUsableDateFrom_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateFrom)), "") %>
				</select>
				日
				<span id="idUsableDateFrom_Weekday">　</span>
				<img name="imgUsableDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaUsableDateFrom_Editable" class="nodisp">
					<input type="text" id="txtUsableDateFrom_Y" name="txtUsableDateFrom_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateFrom)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="selUsableDateFrom_M" name="selUsableDateFrom_M">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateFrom)), "") %>
					</select>
					月
					<select id="selUsableDateFrom_D" name="selUsableDateFrom_D">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateFrom)), "") %>
					</select>
					日
					<span id="idUsableDateFrom_Weekday">　</span>
					<img name="imgUsableDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
				</div>
				<div id="idAreaUsableDateFrom_ReadOnly">
					<% = afFormatDateString(apstrUsableDateFrom) %>
				</div>
			</td>
			<%
		End Select
	Case "UsableDateTo"
		'*-- 取扱終了日
		xClass = afGetCellFieldClass(vKey, apstrUsableDateTo, apstrCurrent_UsableDateTo)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = afFormatDateString(apstrUsableDateTo) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtUsableDateTo_Y" name="txtUsableDateTo_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateTo)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selUsableDateTo_M" name="selUsableDateTo_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateTo)), "") %>
				</select>
				月
				<select id="selUsableDateTo_D" name="selUsableDateTo_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateTo)), "") %>
				</select>
				日
				<span id="idUsableDateTo_Weekday">　</span>
				<img name="imgUsableDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaUsableDateTo_Editable" class="nodisp">
					<input type="text" id="txtUsableDateTo_Y" name="txtUsableDateTo_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateTo)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="selUsableDateTo_M" name="selUsableDateTo_M">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateTo)), "") %>
					</select>
					月
					<select id="selUsableDateTo_D" name="selUsableDateTo_D">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateTo)), "") %>
					</select>
					日
					<span id="idUsableDateTo_Weekday">　</span>
					<img name="imgUsableDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
				</div>
				<div id="idAreaUsableDateTo_ReadOnly">
					<% = afFormatDateString(apstrUsableDateTo) %>
				</div>
			</td>
			<%
		End Select
	Case "DaiBunrui"
		'*-- 大分類
		If apblnShowShokuzaiBunrui Then
			xClass = afGetCellFieldClass(vKey, apintDaiBunruiCd, apintCurrent_DaiBunruiCd)
		Else
			xClass = afGetCellFieldClass(vKey, apintDaiBunruiCd, apintDaiBunruiCd)
		End If
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = apstrDaiBunruiName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<select id="idDaiBunruiSelector" name="selDaiBunruiCd" style="width: 160px">
				</select>
				<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = apintDaiBunruiCd %>">
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			</td>
			<%
		End Select
	Case "ChuBunrui"
		'*-- 中分類
		If apblnShowShokuzaiBunrui Then
			xClass = afGetCellFieldClass(vKey, apintChuBunruiCd, apintCurrent_ChuBunruiCd)
		Else
			xClass = afGetCellFieldClass(vKey, apintChuBunruiCd, apintChuBunruiCd)
		End If
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = apstrChuBunruiName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<select id="idChuBunruiSelector" name="selChuBunruiCd" style="width: 160px">
				</select>
				<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = apintChuBunruiCd %>">
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="2">
				<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"  value="idDaiBunruiSelector">
			</td>
			<%
		End Select
	Case "ShiireKubun"
		'*-- 仕入区分
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetShiireKubunName(apintShiireKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selShiireKubun" name="selShiireKubun" style="width: 160px">
					<option value="<% = P_CON_SHIIRE_KUBUN_SHIIRE %>" <% = cfCompareToSelected(apintShiireKubun, P_CON_SHIIRE_KUBUN_SHIIRE) %>>仕入</option>
					<option value="<% = P_CON_SHIIRE_KUBUN_HONBU_SHUKKO %>" <% = cfCompareToSelected(apintShiireKubun, P_CON_SHIIRE_KUBUN_HONBU_SHUKKO) %>>本部出庫</option>
				</select>
			</td>
			<%
		End Select
	Case "KeihiKubun"
		'*-- 経費区分
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetKeihiKubunName(apintKeihiKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selKeihiKubun" name="selKeihiKubun" style="width: 160px">
					<option value="<% = P_CON_KEIHI_KUBUN_SHIIRE %>" <% = cfCompareToSelected(apintKeihiKubun, P_CON_KEIHI_KUBUN_SHIIRE) %>>仕入</option>
					<option value="<% = P_CON_KEIHI_KUBUN_SHOUMOUHIN %>" <% = cfCompareToSelected(apintKeihiKubun, P_CON_KEIHI_KUBUN_SHOUMOUHIN) %>>消耗品</option>
				</select>
			</td>
			<%
		End Select
	Case "ShohinInfoKanriKubun"
	    '*-- 商品情報管理区分
	    Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetShohinInfoKanriKubunName(apintShohinInfoKanriKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field cell_HanseihinKubun_Shokuzai" colspan="<% = vColSpan %>">
					<label for="rdoShohinInfoKanri_<%=P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED%>">
						<input type="radio" name="rdoShohinInfoKanri" id="rdoShohinInfoKanri_<%=P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED %>"
						 class="ShohinInfoKanriKubun" value="<%=P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED%>"
						 <% = cfCompareToChecked(apintShohinInfoKanriKubun, P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED) %> />
						対象外
					</label>
					<label for="rdoShohinInfoKanri_<%=P_CON_SHOHININFO_KANRI_KUBUN_COVERED%>">
						<input type="radio" name="rdoShohinInfoKanri" id="rdoShohinInfoKanri_<%=P_CON_SHOHININFO_KANRI_KUBUN_COVERED %>"
						 class="ShohinInfoKanriKubun" value="<%=P_CON_SHOHININFO_KANRI_KUBUN_COVERED%>"
						 <% = cfCompareToChecked(apintShohinInfoKanriKubun, P_CON_SHOHININFO_KANRI_KUBUN_COVERED) %> />
						対象
					</label>
			</td>
			<%
		End Select
	Case "TanabanKubun"
		'*-- 棚番
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrTanabanName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selTanabanCd" name="selTanabanCd" style="width: 160px">
					<% Call csMakeTblList3(aparrTanabanTbl, apintTanabanCnt, 0, 1, apintTanabanCd, 0, "選択無し") %>
				</select>
			</td>
			<%
		End Select
	Case "ShohinKubun"
		'*-- 商品区分（PB/NB区分）
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetShohinKubunName(apintShohinKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selShohinKubun" name="selShohinKubun" style="width: 160px">
					<option value="<% = P_CON_SHOHIN_KUBUN_NB %>" <% = cfCompareToSelected(apintShohinKubun, P_CON_SHOHIN_KUBUN_NB) %>>NB商品</option>
					<option value="<% = P_CON_SHOHIN_KUBUN_PB %>" <% = cfCompareToSelected(apintShohinKubun, P_CON_SHOHIN_KUBUN_PB) %>>PB商品</option>
				</select>
			</td>
			<%
		End Select
	Case "JishaKanriKoumoku"
		'*-- 自社管理項目
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrJishaKanriKoumoku %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtJishaKanriKoumoku" name="txtJishaKanriKoumoku" value="<% = apstrJishaKanriKoumoku %>" maxlength="50" style="width: 370px;" />
			</td>
			<%
		End Select
	Case "LossKanriTaishoKubun"
		'*-- ロス管理対象区分
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetLossKanriTaishoKubunName(apintLossKanriTaishoKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<label for="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI%>">
					<input type="radio" name="rdoLossKanriTaishoKubun" id="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI%>"
					 value="<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI%>"
					 <% = cfCompareToChecked(apintLossKanriTaishoKubun, P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI) %> />
					対象(棚ロス、廃棄ロス)
				</label>
				<label for="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY%>">
					<input type="radio" name="rdoLossKanriTaishoKubun" id="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY%>"
					 value="<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY%>"
					 <% = cfCompareToChecked(apintLossKanriTaishoKubun, P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY) %> />
					対象(廃棄ロスのみ)
				</label>
				<label for="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED%>">
					<input type="radio" name="rdoLossKanriTaishoKubun" id="rdoLossKanriTaishoKubun_<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED%>"
					 value="<%=P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED%>"
					 <% = cfCompareToChecked(apintLossKanriTaishoKubun, P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED) %> />
					対象外
				</label>
			</td>
			<%
		End Select
        Case "KowakeTaishoKubun"
	    '*-- 小分け対象区分
	    Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = afGetKowakeTaishoKubunName(apintKowakeTaishoKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<label for="rdoKowakeTaishoKubun_<%=P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED%>">
						<input type="radio" name="rdoKowakeTaishoKubun" id="rdoKowakeTaishoKubun_<%=P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED%>"
						 class="KowakeTaishoKubun" value="<%=P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED%>"
						 <% = cfCompareToChecked(apintKowakeTaishoKubun, P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED) %> />
						対象外
					</label>
					<label for="rdoKowakeTaishoKubun_<%=P_CON_KOWAKE_TAISHO_KUBUN_COVERED%>">
						<input type="radio" name="rdoKowakeTaishoKubun" id="rdoKowakeTaishoKubun_<%=P_CON_KOWAKE_TAISHO_KUBUN_COVERED%>"
						 class="KowakeTaishoKubun" value="<%=P_CON_KOWAKE_TAISHO_KUBUN_COVERED%>"
						 <% = cfCompareToChecked(apintKowakeTaishoKubun,P_CON_KOWAKE_TAISHO_KUBUN_COVERED) %> />
						対象
					</label>
			</td>
			<%
		End Select
	Case "Shiiresaki"
		'*-- 仕入先
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrShiiresakiName %>
				<select id="selShiiresakiCd" class="nodisp">
					<option value="<% = aplngShiiresakiCd %>" selected><% = apstrShiiresakiName %></option>
				</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selShiiresakiCd" name="selShiiresakiCd" style="width: 300px">
					<% Call csMakeTblList(aparrShiiresakiTbl, apintShiiresakiCnt, 0, 1, aplngShiiresakiCd) %>
				</select>
			</td>
			<%
		End Select
	Case "GyoshaShokuzaiCd"
		'*-- 業者食材コード
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrGyoshaShokuzaiCd %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtGyoshaShokuzaiCd" name="txtGyoshaShokuzaiCd" value="<% = apstrGyoshaShokuzaiCd %>"
				 maxlength="13"
				 class="txtNum13"
				 style="text-align: left;" />
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaGyoshaShokuzaiCd_Editable" class="nodisp">
					<input type="text" id="txtGyoshaShokuzaiCd" name="txtGyoshaShokuzaiCd" value="<% = apstrGyoshaShokuzaiCd %>"
					 maxlength="13"
					 class="txtNum13"
					 style="text-align: left;" />
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idAreaGyoshaShokuzaiCd_ReadOnly">
					<% = apstrGyoshaShokuzaiCd %>
				</div>
			</td>
			<%
		End Select
	Case "GyoshaShokuzaiName"
		'*-- 業者食材名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrGyoshaShokuzaiName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtGyoshaShokuzaiName" name="txtGyoshaShokuzaiName" value="<% = apstrGyoshaShokuzaiName %>" maxlength="50" 
				    style="width: 370px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角25文字まで)
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaGyoshaShokuzaiName_Editable" class="nodisp">
					<input type="text" id="txtGyoshaShokuzaiName" name="txtGyoshaShokuzaiName" value="<% = apstrGyoshaShokuzaiName %>" maxlength="50" 
					    style="width: 370px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角25文字まで)
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idAreaGyoshaShokuzaiName_ReadOnly">
					<% = apstrGyoshaShokuzaiName %>
				</div>
			</td>
			<%
		End Select
	Case "GyoshaShokuzaiKanaName"
		'*-- 業者食材ｶﾅ名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrGyoshaShokuzaiKanaName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtGyoshaShokuzaiKanaName" name="txtGyoshaShokuzaiKanaName" value="<% = apstrGyoshaShokuzaiKanaName %>" maxlength="50" 
				    style="width: 250px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角30文字まで)
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaGyoshaShokuzaiKanaName_Editable" class="nodisp">
					<input type="text" id="txtGyoshaShokuzaiKanaName" name="txtGyoshaShokuzaiKanaName" value="<% = apstrGyoshaShokuzaiKanaName %>" maxlength="50" 
					    style="width: 250px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角30文字まで)
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idAreaGyoshaShokuzaiKanaName_ReadOnly">
					<% = apstrGyoshaShokuzaiKanaName %>
				</div>
			</td>
			<%
		End Select
	Case "KikakuName"
		'*-- 規格
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrKikakuName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtKikakuName" name="txtKikakuName" value="<% = apstrKikakuName %>" maxlength="20" 
				    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角10文字まで)
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaKikakuName_Editable" class="nodisp">
					<input type="text" id="txtKikakuName" name="txtKikakuName" value="<% = apstrKikakuName %>" maxlength="20" 
					    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角10文字まで)
				</div>
				<div id="idAreaKikakuName_ReadOnly">
					<% = apstrKikakuName %>
				</div>
			</td>
			<%
		End Select
	Case "KikakuKanaName"
		'*-- 規格ｶﾅ名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrKikakuKanaName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtKikakuKanaName" name="txtKikakuKanaName" value="<% = apstrKikakuKanaName %>" maxlength="20" 
				    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角20文字まで)
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaKikakuKanaName_Editable" class="nodisp">
					<input type="text" id="txtKikakuKanaName" name="txtKikakuKanaName" value="<% = apstrKikakuKanaName %>" maxlength="20" 
					    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角20文字まで)
				</div>
				<div id="idAreaKikakuKanaName_ReadOnly">
					<% = apstrKikakuKanaName %>
				</div>
			</td>
			<%
		End Select
	Case "HaisouPatternCd"
		'*-- 仕入先配送パターン
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrHaisouPatternName %>
                <input type="hidden" id="selHaisouPatternCd"  name="selHaisouPatternCd"  value="<% = apintHaisouPatternCd %>">
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selHaisouPatternCd" name="selHaisouPatternCd" style="width: 160px">
				</select>
				<input type="hidden" id="selHaisouPatternCd_InitValue"    value="<% = apintHaisouPatternCd %>">
				<input type="hidden" id="selHaisouPatternCd_FlagNoSelect" value="1">
				<input type="hidden" id="selHaisouPatternCd_ValueType"    value="<% = G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="selHaisouPatternCd_IdShiiresakiSelect" value="selShiiresakiCd">
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaHaisouPatternCd_Editable" class="nodisp">
					<select id="selHaisouPatternCd" name="selHaisouPatternCd" style="width: 160px">
					</select>
					<input type="hidden" id="selHaisouPatternCd_InitValue"    value="<% = apintHaisouPatternCd %>">
					<input type="hidden" id="selHaisouPatternCd_FlagNoSelect" value="1">
					<input type="hidden" id="selHaisouPatternCd_ValueType"    value="<% = G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
					<input type="hidden" id="selHaisouPatternCd_IdShiiresakiSelect" value="selShiiresakiCd">
				</div>
				<div id="idAreaHaisouPatternCd_ReadOnly">
					<% = apstrHaisouPatternName %>
				</div>
			</td>
			<%
		End Select
	Case "HonbuHaisouPatternCd"
		'*-- 配送パターン
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrHonbuHaisouPatternName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selHonbuHaisouPatternCd" name="selHonbuHaisouPatternCd" style="width: 160px" disabled>
					<% Call csMakeTblList3(aparrHaisouPatternTbl, apintHaisouPatternCnt, 0, 1, apintHonbuHaisouPatternCd, "0", "基本配送") %>
				</select>
			</td>
			<%
		End Select
	Case "OptionalHaisouPattern", "HonbuOptionalHaisouPattern"
		'*-- 追加配送パターン
		If vKey = "HonbuOptionalHaisouPattern" Then
			xId = "idHonbuOptionalHaisouPattern"
			xIdImg = "imgAddHonbuOptionalHaisouPattern"
			xName = apstrHonbuOptionalHaisouPatternName
		Else
			xId = "idOptionalHaisouPattern"
			xIdImg = "imgAddOptionalHaisouPattern"
			xName = apstrOptionalHaisouPatternName
		End If
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = xName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="<% = xId %>"><% = xName %></span>
				<img src="<% = G_CON_IMG_BTN_SUB_ADDTION %>" name="<% = xIdImg %>" id="<% = xIdImg %>" alt="追加" class="img_left img_button" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<span id="<% = xId %>"><% = xName %></span>
					<img src="<% = G_CON_IMG_BTN_SUB_ADDTION %>" name="<% = xIdImg %>" id="<% = xIdImg %>" alt="追加" class="img_left img_button" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = xName %>
				</div>
			</td>
			<%
		End Select
	Case "OldHonbuBaika", "OldHonbuBaika_2", "OldHonbuBaika_3", _
		 "NewHonbuBaika", "NewHonbuBaika_2", "NewHonbuBaika_3"
		'*-- 本部旧売価・本部新売価
		Select Case vKey
		Case "OldHonbuBaika"
			xId       = "txtOldHonbuBaika"
			xValue    = apcurOldHonbuBaika
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika) & " cell_tanka"
		Case "OldHonbuBaika_2"
			xId       = "txtOldHonbuBaika_2"
			xValue    = apcurOldHonbuBaika_2
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika_2) & " cell_tanka2"
		Case "OldHonbuBaika_3"
			xId       = "txtOldHonbuBaika_3"
			xValue    = apcurOldHonbuBaika_3
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika_3) & " cell_tanka3"
		Case "NewHonbuBaika"
			xId       = "txtNewHonbuBaika"
			xValue    = apcurNewHonbuBaika
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewHonbuBaika"" class=""nodisp"" />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika) & " cell_tanka"
		Case "NewHonbuBaika_2"
			xId       = "txtNewHonbuBaika_2"
			xValue    = apcurNewHonbuBaika_2
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewHonbuBaika_2"" class=""nodisp"" />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika_2) & " cell_tanka2"
		Case "NewHonbuBaika_3"
			xId       = "txtNewHonbuBaika_3"
			xValue    = apcurNewHonbuBaika_3
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewHonbuBaika_3"" class=""nodisp"" />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatKingaku(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "OldHonbuBaika_2", "OldHonbuBaika_3", "NewHonbuBaika_2", "NewHonbuBaika_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatKingaku(xValue) %>
				</div>
			</td>
			<%
		End Select
	Case "OldTenpoBaika", "OldTenpoBaika_2", "OldTenpoBaika_3", _
		 "NewTenpoBaika", "NewTenpoBaika_2", "NewTenpoBaika_3"
		'*-- 店舗旧売価・店舗新売価
		Select Case vKey
		Case "OldTenpoBaika"
			xId             = "txtOldTenpoBaika"
			xValue          = apcurOldTenpoBaika
			xResult         = apcurOldTenpoBaikaResult
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun
			xIdResult       = "idOldTenpoBaikaResult"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika) & " cell_tanka1"
		Case "OldTenpoBaika_2"
			xId             = "txtOldTenpoBaika_2"
			xValue          = apcurOldTenpoBaika_2
			xResult         = apcurOldTenpoBaikaResult_2
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_2
			xIdResult       = "idOldTenpoBaikaResult_2"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika_2) & " cell_tanka2"
		Case "OldTenpoBaika_3"
			xId             = "txtOldTenpoBaika_3"
			xValue          = apcurOldTenpoBaika_3
			xResult         = apcurOldTenpoBaikaResult_3
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_3
			xIdResult       = "idOldTenpoBaikaResult_3"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika_3) & " cell_tanka3"
		Case "NewTenpoBaika"
			xId             = "txtNewTenpoBaika"
			xValue          = apcurNewTenpoBaika
			xResult         = apcurNewTenpoBaikaResult
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun
			xIdResult       = "idNewTenpoBaikaResult"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewTenpoBaika"" class=""nodisp"" />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika) & " cell_tanka1"
		Case "NewTenpoBaika_2"
			xId             = "txtNewTenpoBaika_2"
			xValue          = apcurNewTenpoBaika_2
			xResult         = apcurNewTenpoBaikaResult_2
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_2
			xIdResult       = "idNewTenpoBaikaResult_2"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewTenpoBaika_2"" class=""nodisp"" />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika_2) & " cell_tanka2"
		Case "NewTenpoBaika_3"
			xId             = "txtNewTenpoBaika_3"
			xValue          = apcurNewTenpoBaika_3
			xResult         = apcurNewTenpoBaikaResult_3
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_3
			xIdResult       = "idNewTenpoBaikaResult_3"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewTenpoBaika_3"" class=""nodisp"" />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatDecimal(xValue, 2) %>（<% = afFormatKingaku(xResult) %>）<br />
					（<% = afGetTenpoTankaTekiyouKubunName(xTekiyouKubun) %>）
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "OldTenpoBaika_2", "OldTenpoBaika_3", "NewTenpoBaika_2", "NewTenpoBaika_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
					（<span id="<% = xIdResult %>"><% = afFormatKingaku(xResult) %></span>）<br />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
					（<span id="<% = xIdResult %>"><% = afFormatKingaku(xResult) %></span>）<br />
					<select id="<% = xIdTekiyouKubun %>" name="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>>UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>>UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>>固定金額</option>
					</select>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatDecimal(xValue, 2) %>（<% = afFormatKingaku(xResult) %>）<br />
					（<% = afGetTenpoTankaTekiyouKubunName(xTekiyouKubun) %>）
				</div>
			</td>
			<%
		End Select
	Case "OldFurikaeTanka", "NewFurikaeTanka"
		'*-- 旧振替単価・新振替単価
		Select Case vKey
		Case "OldFurikaeTanka"
			xId             = "txtOldFurikaeTanka"
			xValue          = apcurOldFurikaeTanka
			xResult         = apcurOldFurikaeTankaResult
			xTekiyouKubun   = apintOldFurikaeTankaTekiyouKubun
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
		Case "NewFurikaeTanka"
			xId             = "txtNewFurikaeTanka"
			xValue          = apcurNewFurikaeTanka
			xResult         = apcurNewFurikaeTankaResult
			xTekiyouKubun   = apintNewFurikaeTankaTekiyouKubun
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ id=""imgRequiredNewFurikaeTanka"" class=""nodisp"" />"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatKingaku(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
			</td>
			<%
		End Select
	Case "OldTenpoTankaTekiyouKubun", "OldTenpoTankaTekiyouKubun_2", "OldTenpoTankaTekiyouKubun_3", _
		 "NewTenpoTankaTekiyouKubun", "NewTenpoTankaTekiyouKubun_2", "NewTenpoTankaTekiyouKubun_3", _
		 "OldFurikaeTankaTekiyouKubun", "NewFurikaeTankaTekiyouKubun"
		'*-- 店舗旧単価適用区分・店舗新単価適用区分・旧振替単価適用区分・新振替単価適用区分
		Select Case vKey
		Case "OldTenpoTankaTekiyouKubun"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "OldTenpoTankaTekiyouKubun_2"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_2
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2 nodisp"
		Case "OldTenpoTankaTekiyouKubun_3"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_3
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3 nodisp"
		Case "NewTenpoTankaTekiyouKubun"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "NewTenpoTankaTekiyouKubun_2"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_2
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2 nodisp"
		Case "NewTenpoTankaTekiyouKubun_3"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_3
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3 nodisp"
		Case "OldFurikaeTankaTekiyouKubun"
			xTekiyouKubun   = apintOldFurikaeTankaTekiyouKubun
			xIdTekiyouKubun = "selOldFurikaeTankaTekiyouKubun"
			xClass          = "cell_field"
		Case "NewFurikaeTankaTekiyouKubun"
			xTekiyouKubun   = apintNewFurikaeTankaTekiyouKubun
			xIdTekiyouKubun = "selNewFurikaeTankaTekiyouKubun"
			xClass          = "cell_field"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="<% = xIdTekiyouKubun %>" name="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>>UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>>UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>>固定金額</option>
					</select>
			</td>
			<%
		End Select
	Case "NewTankaBeginDate"
		'*-- 新単価開始日
		xValue   = apstrNewTankaBeginDate
		xIdYear  = "txtNewTankaBeginDate_Y"
		xIdMonth = "selNewTankaBeginDate_M"
		xIdDate  = "selNewTankaBeginDate_D"
		xId      = "idNewTankaBeginDate_Weekday"
		xIdImg   = "imgNewTankaBeginDate_Calender"
		xClass   = afGetCellFieldClass(vKey, xValue, apstrCurrent_NewTankaBeginDate) & " cell_tanka1"
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatDateString(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xIdYear %>" name="<% = xIdYear %>" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(xValue)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="<% = xIdMonth %>" name="<% = xIdMonth %>">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(xValue)), "") %>
					</select>
					月
					<select id="<% = xIdDate %>" name="<% = xIdDate %>">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(xValue)), "") %>
					</select>
					日
					<span id="<% = xId %>">　</span>
					<img id="<% = xIdImg %>"name="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>"
					 class="point imgCalender img_button" alt="カレンダーを表示します"
					 /><img id="<% = xIdImg %>_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="img_button img_nodisp" style="vertical-align: middle;" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xIdYear %>" name="<% = xIdYear %>" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(xValue)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="<% = xIdMonth %>" name="<% = xIdMonth %>">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(xValue)), "") %>
					</select>
					月
					<select id="<% = xIdDate %>" name="<% = xIdDate %>">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(xValue)), "") %>
					</select>
					日
					<span id="<% = xId %>"></span>
					<img name="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>"
					 class="point imgCalender img_button" alt="カレンダーを表示します"
					 /><img name="<% = xIdImg %>_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="img_button img_nodisp" style="vertical-align: middle;" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatDateString(xValue) %>
				</div>
			</td>
			<%
		End Select
	Case "Edit_NewTankaBeginDate"
		'*-- 新単価開始日(編集専用)
		xIdYear  = "txtEdit_NewTankaBeginDate_Y"
		xIdMonth = "selEdit_NewTankaBeginDate_M"
		xIdDate  = "selEdit_NewTankaBeginDate_D"
		xId      = "idEdit_NewTankaBeginDate_Weekday"
		xIdImg   = "imgEdit_NewTankaBeginDate_Calender"
		xClass   = "cell_field cell_tanka1"
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="<% = xIdYear %>" class="txtNum4" maxlength="4" value=""
				 style="vertical-align:middle;" />
				年
				<select id="<% = xIdMonth %>">
					<% Call csMakeNumberList(1, 12, 2, "", "") %>
				</select>
				月
				<select id="<% = xIdDate %>">
					<% Call csMakeNumberList(1, 31, 2, "", "") %>
				</select>
				日
				<span id="<% = xId %>">　</span>
				<img name="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
	Case "Edit_NewHonbuBaika", "Edit_NewHonbuBaika_2", "Edit_NewHonbuBaika_3"
		'*-- 新本部売価(編集専用)
		Select Case vKey
		Case "Edit_NewHonbuBaika"
			xId    = "txtEdit_NewHonbuBaika"
			xClass = "cell_field cell_tanka1"
		Case "Edit_NewHonbuBaika_2"
			xId    = "txtEdit_NewHonbuBaika_2"
			xClass = "cell_field cell_tanka2"
		Case "Edit_NewHonbuBaika_3"
			xId    = "txtEdit_NewHonbuBaika_3"
			xClass = "cell_field cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="<% = xId %>" class="txtNum10" maxlength="10" value=""
				 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
			</td>
			<%
		End Select
	Case "Edit_NewTenpoBaika", "Edit_NewTenpoBaika_2", "Edit_NewTenpoBaika_3"
		'*-- 新店舗売価(編集専用)
		Select Case vKey
		Case "Edit_NewTenpoBaika"
			xId             = "txtEdit_NewTenpoBaika"
			xIdResult       = "idEdit_NewTenpoBaikaResult"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "Edit_NewTenpoBaika_2"
			xId             = "txtEdit_NewTenpoBaika_2"
			xIdResult       = "idEdit_NewTenpoBaikaResult_2"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2"
		Case "Edit_NewTenpoBaika_3"
			xId             = "txtEdit_NewTenpoBaika_3"
			xIdResult       = "idEdit_NewTenpoBaikaResult_3"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" class="txtNum10" maxlength="10" value=""
					 onblur="asCalculateBaika('<% = vKey %>');" />
					（<span id="<% = xIdResult %>">0.00</span>）<br />
					<select id="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" >UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" >UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" selected>固定金額</option>
					</select>
			</td>
			<%
		End Select
	Case "HacchuTani", "HacchuTani_2", "HacchuTani_3", "HonbuHacchuTani"
		'*-- 発注単位
		Select Case vKey
		Case "HacchuTani"
			xId    = "selHacchuTani"
			xValue = apintHacchuTani
			xName  = apstrHacchuTaniName
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani) & " cell_tanka1"
		Case "HacchuTani_2"
			xId    = "selHacchuTani_2"
			xValue = apintHacchuTani_2
			xName  = apstrHacchuTaniName_2
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani_2) & " cell_tanka2"
		Case "HacchuTani_3"
			xId    = "selHacchuTani_3"
			xValue = apintHacchuTani_3
			xName  = apstrHacchuTaniName_3
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani_3) & " cell_tanka3"
		Case "HonbuHacchuTani"
			xId    = "selHonbuHacchuTani"
			xValue = apintHonbuHacchuTani
			xName  = apstrHonbuHacchuTaniName
			xClass = "cell_field"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = xName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "HacchuTani_2", "HacchuTani_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="<% = xId %>" name="<% = xId %>" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, xValue) %>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<select id="<% = xId %>" name="<% = xId %>" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, xValue) %>
					</select>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = xName %>
				</div>
			</td>
			<%
		End Select
	Case "HacchuIrisu", "HacchuIrisu_2", "HacchuIrisu_3", "HonbuHacchuIrisu"
		'*-- 発注入数
		Select Case vKey
		Case "HacchuIrisu"
			xId    = "txtHacchuIrisu"
			xValue = apcurHacchuIrisu
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu) & " cell_tanka1"
		Case "HacchuIrisu_2"
			xId    = "txtHacchuIrisu_2"
			xValue = apcurHacchuIrisu_2
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu_2) & " cell_tanka2"
		Case "HacchuIrisu_3"
			xId    = "txtHacchuIrisu_3"
			xValue = apcurHacchuIrisu_3
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu_3) & " cell_tanka3"
		Case "HonbuHacchuIrisu"
			xId    = "txtHonbuHacchuIrisu"
			xValue = apcurHonbuHacchuIrisu
			xClass = "cell_field"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatDecimal(xValue, 3) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "HacchuIrisu_2", "HacchuIrisu_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 3) %>" />
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 3) %>" />
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatDecimal(xValue, 3) %>
				</div>
			</td>
			<%
		End Select
	Case "ShokuzaiBikou", "ShokuzaiBikou_2", "ShokuzaiBikou_3"
		'*-- 食材備考
		Select Case vKey
		Case "ShokuzaiBikou"
			xId    = "txtShokuzaiBikou"
			xValue = apstrShokuzaiBikou
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou) & " cell_tanka1"
		Case "ShokuzaiBikou_2"
			xId    = "txtShokuzaiBikou_2"
			xValue = apstrShokuzaiBikou_2
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou_2) & " cell_tanka2"
		Case "ShokuzaiBikou_3"
			xId    = "txtShokuzaiBikou_3"
			xValue = apstrShokuzaiBikou_3
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afConvertTextForHtml(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "ShokuzaiBikou_2", "ShokuzaiBikou_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<textarea id="<% = xId %>" name="<% = xId %>" style="width:220px; height:50px;"><% = cfHtmlEncode(xValue) %></textarea>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<textarea id="<% = xId %>" name="<% = xId %>" style="width:220px; height:50px;"><% = cfHtmlEncode(xValue) %></textarea>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afConvertTextForHtml(xValue) %>
				</div>
			</td>
			<%
		End Select
	Case "TankaTani"
		'*-- 単価単位（在庫単位）
		xClass = afGetCellFieldClass(vKey, apintTankaTani, apintCurrent_TankaTani)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = apstrTankaTaniName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selTankaTani" name="selTankaTani" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintTankaTani) %>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaTankaTani_Editable" class="nodisp">
					<select id="selTankaTani" name="selTankaTani" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintTankaTani) %>
					</select>
				</div>
				<div id="idAreaTankaTani_ReadOnly">
					<% = apstrTankaTaniName %>
				</div>
			</td>
			<%
		End Select
	Case "DecimalHacchu"
		'*-- 小数発注
		xClass = afGetCellFieldClass(vKey, apintDecimalHacchu, apintCurrent_DecimalHacchu)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetDecimalHacchuName(apintDecimalHacchu) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_FALSE) %> />
						しない
					</label>
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_TRUE) %> />
						する
					</label>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaDecimalHacchu_Editable" class="nodisp">
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_FALSE) %> />
						しない
					</label>
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_TRUE) %> />
						する
					</label>
				</div>
				<div id="idAreaDecimalHacchu_ReadOnly">
					<% = afGetDecimalHacchuName(apintDecimalHacchu) %>
				</div>
			</td>
			<%
		End Select
	Case "TaxKubun"
		'*-- 消費税区分
		xClass = afGetCellFieldClass(vKey, apintTaxKubun, apintCurrent_TaxKubun)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetTaxKubunName(apintTaxKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selTaxKubun" name="selTaxKubun" style="width: 160px">
						<option value="<% = P_CON_TAX_KUBUN_SOTOZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_SOTOZEI) %>>外税</option>
						<option value="<% = P_CON_TAX_KUBUN_UCHIZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_UCHIZEI) %>>内税</option>
						<option value="<% = P_CON_TAX_KUBUN_HIKAZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_HIKAZEI) %>>非課税</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaTaxKubun_Editable" class="nodisp">
					<select id="selTaxKubun" name="selTaxKubun" style="width: 160px">
						<option value="<% = P_CON_TAX_KUBUN_SOTOZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_SOTOZEI) %>>外税</option>
						<option value="<% = P_CON_TAX_KUBUN_UCHIZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_UCHIZEI) %>>内税</option>
						<option value="<% = P_CON_TAX_KUBUN_HIKAZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_HIKAZEI) %>>非課税</option>
					</select>
				</div>
				<div id="idAreaTaxKubun_ReadOnly">
					<% = afGetTaxKubunName(apintTaxKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "HacchuKubun"
		'*-- 発注区分
		xClass = afGetCellFieldClass(vKey, apintHacchuKubun, apintCurrent_HacchuKubun)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetHacchuKubunName(apintHacchuKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selHacchuKubun" name="selHacchuKubun" style="width: 160px">
						<option value="<% = P_CON_HACCHU_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_NORMAL) %>>通常</option>
						<option value="<% = P_CON_HACCHU_KUBUN_SECONDARY_ORDER %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_SECONDARY_ORDER) %>>二次店発注</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaHacchuKubun_Editable" class="nodisp">
					<select id="selHacchuKubun" name="selHacchuKubun" style="width: 160px">
						<option value="<% = P_CON_HACCHU_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_NORMAL) %>>通常</option>
						<option value="<% = P_CON_HACCHU_KUBUN_SECONDARY_ORDER %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_SECONDARY_ORDER) %>>二次店発注</option>
					</select>
				</div>
				<div id="idAreaHacchuKubun_ReadOnly">
					<% = afGetHacchuKubunName(apintHacchuKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "ButsuryuKubun"
		'*-- 物流区分
		xClass = afGetCellFieldClass(vKey, apintButsuryuKubun, apintCurrent_ButsuryuKubun)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetButsuryuKubunName(apintButsuryuKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selButsuryuKubun" name="selButsuryuKubun" style="width: 160px">
						<option value="<% = P_CON_BUTSURYU_CHOKUSOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_CHOKUSOU) %>>直送</option>
						<option value="<% = P_CON_BUTSURYU_IKKATSU_BUTSURYU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_IKKATSU_BUTSURYU) %>>一括物流</option>
						<option value="<% = P_CON_BUTSURYU_KYODOU_HAISOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_KYODOU_HAISOU) %>>共同配送</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaButsuryuKubun_Editable" class="nodisp">
					<select id="selButsuryuKubun" name="selButsuryuKubun" style="width: 160px">
						<option value="<% = P_CON_BUTSURYU_CHOKUSOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_CHOKUSOU) %>>直送</option>
						<option value="<% = P_CON_BUTSURYU_IKKATSU_BUTSURYU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_IKKATSU_BUTSURYU) %>>一括物流</option>
						<option value="<% = P_CON_BUTSURYU_KYODOU_HAISOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_KYODOU_HAISOU) %>>共同配送</option>
					</select>
				</div>
				<div id="idAreaButsuryuKubun_ReadOnly">
					<% = afGetButsuryuKubunName(apintButsuryuKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "ShokuchiKubun"
		'*-- 諸口区分
		xClass = afGetCellFieldClass(vKey, apintShokuchiKubun, apintCurrent_ShokuchiKubun)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetShokuchiKubunName(apintShokuchiKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selShokuchiKubun" name="selShokuchiKubun" style="width: 160px" onchange="asChangeShokuchiKubun(this)">
						<option value="<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_IPPAN) %>>　</option>
						<option value="<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_SHOKUCHI) %>>諸口</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaShokuchiKubun_Editable" class="nodisp">
					<select id="selShokuchiKubun" name="selShokuchiKubun" style="width: 160px" onchange="asChangeShokuchiKubun(this)">
						<option value="<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_IPPAN) %>>　</option>
						<option value="<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_SHOKUCHI) %>>諸口</option>
					</select>
				</div>
				<div id="idAreaShokuchiKubun_ReadOnly">
					<% = afGetShokuchiKubunName(apintShokuchiKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "SoubahinKubun"
		'*-- 相場品区分
		xClass = afGetCellFieldClass(vKey, apintSoubahinKubun, apintCurrent_SoubahinKubun)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetSoubahinKubunName(apintShokuchiKubun, apintSoubahinKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then %>
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px" disabled>
						<option value="<% = apintSoubahinKubun %>" selected>　</option>
					</select>
					<% Else %>
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px"><%'相場品(通常)はリストから取り除く %>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_NORMAL) %>>　</option>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_SOUBAHIN %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_SOUBAHIN) %>>相場品</option>
					</select>
					<% End If %>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaSoubahinKubun_Editable" class="nodisp">
					<% If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then %>
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px" disabled>
						<option value="<% = apintSoubahinKubun %>" selected>　</option>
					</select>
					<% Else %>
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px"><%'相場品(通常)はリストから取り除く %>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_NORMAL) %>>　</option>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_SOUBAHIN %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_SOUBAHIN) %>>相場品</option>
					</select>
					<% End If %>
				</div>
				<div id="idAreaSoubahinKubun_ReadOnly">
					<% = afGetSoubahinKubunName(apintShokuchiKubun, apintSoubahinKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "PrevOldHonbuBaika", "PrevOldHonbuBaika_2", "PrevOldHonbuBaika_3", _
		 "PrevOldTenpoBaika", "PrevOldTenpoBaika_2", "PrevOldTenpoBaika_3", _
		 "PrevNewHonbuBaika", "PrevNewHonbuBaika_2", "PrevNewHonbuBaika_3", _
		 "PrevNewTenpoBaika", "PrevNewTenpoBaika_2", "PrevNewTenpoBaika_3"
		'*-- 前回本部旧売価・前回店舗旧売価・前回本部新売価・前回店舗新売価
		Select Case vKey
		Case "PrevOldHonbuBaika"
			xId = "idPrevOldHonbuBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka", 0) = 1 Then
				xValue = apcurForPrevOldHonbuBaika
			Else
				xValue = apcurPrevOldHonbuBaika
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika) & " cell_tanka1"
		Case "PrevOldHonbuBaika_2"
			xId = "idPrevOldHonbuBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_2", 0) = 1 Then
				xValue = apcurForPrevOldHonbuBaika_2
			Else
				xValue = apcurPrevOldHonbuBaika_2
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika_2) & " cell_tanka2"
		Case "PrevOldHonbuBaika_3"
			xId = "idPrevOldHonbuBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_3", 0) = 1 Then
				xValue = apcurForPrevOldHonbuBaika_3
			Else
				xValue = apcurPrevOldHonbuBaika_3
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika_3) & " cell_tanka3"
		Case "PrevOldTenpoBaika"
			xId = "idPrevOldTenpoBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka", 0) = 1 Then
				xValue = apcurForPrevOldTenpoBaika
			Else
				xValue = apcurPrevOldTenpoBaika
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika) & " cell_tanka1"
		Case "PrevOldTenpoBaika_2"
			xId = "idPrevOldTenpoBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_2", 0) = 1 Then
				xValue = apcurForPrevOldTenpoBaika_2
			Else
				xValue = apcurPrevOldTenpoBaika_2
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika_2) & " cell_tanka2"
		Case "PrevOldTenpoBaika_3"
			xId = "idPrevOldTenpoBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_3", 0) = 1 Then
				xValue = apcurForPrevOldTenpoBaika_3
			Else
				xValue = apcurPrevOldTenpoBaika_3
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika_3) & " cell_tanka3"
		Case "PrevNewHonbuBaika"
			xId = "idPrevNewHonbuBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka", 0) = 1 Then
				xValue = apcurForPrevNewHonbuBaika
			Else
				xValue = apcurPrevNewHonbuBaika
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika) & " cell_tanka1"
		Case "PrevNewHonbuBaika_2"
			xId = "idPrevNewHonbuBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_2", 0) = 1 Then
				xValue = apcurForPrevNewHonbuBaika_2
			Else
				xValue = apcurPrevNewHonbuBaika_2
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika_2) & " cell_tanka2"
		Case "PrevNewHonbuBaika_3"
			xId = "idPrevNewHonbuBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_3", 0) = 1 Then
				xValue = apcurForPrevNewHonbuBaika_3
			Else
				xValue = apcurPrevNewHonbuBaika_3
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika_3) & " cell_tanka3"
		Case "PrevNewTenpoBaika"
			xId = "idPrevNewTenpoBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka", 0) = 1 Then
				xValue = apcurForPrevNewTenpoBaika
			Else
				xValue = apcurPrevNewTenpoBaika
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika) & " cell_tanka1"
		Case "PrevNewTenpoBaika_2"
			xId = "idPrevNewTenpoBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_2", 0) = 1 Then
				xValue = apcurForPrevNewTenpoBaika_2
			Else
				xValue = apcurPrevNewTenpoBaika_2
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika_2) & " cell_tanka2"
		Case "PrevNewTenpoBaika_3"
			xId = "idPrevNewTenpoBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka_3", 0) = 1 Then
				xValue = apcurForPrevNewTenpoBaika_3
			Else
				xValue = apcurPrevNewTenpoBaika_3
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_ReadOnly">
					<span id="<% = xId %>"><% = afFormatKingaku(xValue) %></span>
				</div>
			</td>
			<%
		End Select
	Case "PrevNewTankaBeginDate"
		'*-- 前回新単価開始日
		Select Case vKey
		Case "PrevNewTankaBeginDate"
			xId = "idPrevNewTankaBeginDate"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM And cfRequestToCInt("hidReflectTanka", 0) = 1 Then
				xValue = apstrForPrevNewTankaBeginDate
			Else
				xValue = apstrPrevNewTankaBeginDate
			End If
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_PrevNewTankaBeginDate) & " cell_tanka1"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_ReadOnly">
					<span id="<% = xId %>"><% = afFormatDateString(xValue) %></span>
				</div>
			</td>
			<%
		End Select
	Case "NewHanseihinBeginDate"
		'*-- 新半製品開始日
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDateString(apstrNewHanseihinBeginDate) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtNewHanseihinBeginDate_Y" name="txtNewHanseihinBeginDate_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrNewHanseihinBeginDate)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selNewHanseihinBeginDate_M" name="selNewHanseihinBeginDate_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrNewHanseihinBeginDate)), "") %>
				</select>
				月
				<select id="selNewHanseihinBeginDate_D" name="selNewHanseihinBeginDate_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrNewHanseihinBeginDate)), "") %>
				</select>
				日
				<span id="idNewHanseihinBeginDate_Weekday">　</span>
				<img name="imgNewHanseihinBeginDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
	Case "OldHanseihinGenka", "NewHanseihinGenka"
		'*-- 半製品原価・新半製品原価
		Select Case vKey
		Case "OldHanseihinGenka"
			xId       = "txtOldHanseihinGenka"
			xValue    = apcurOldHanseihinGenka
		Case "NewHanseihinGenka"
			xId       = "txtNewHanseihinGenka"
			xValue    = apcurNewHanseihinGenka
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatKingaku(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
				 onblur="asCalculateBaika('<% = vKey %>');" />
			</td>
			<%
		End Select
	Case "HanseihinZaikoTani", "HonbuZaikoTani"
		'*-- 在庫単位（単価単位）
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = apintHonbuZaikoTaniName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% If vKey = "HanseihinZaikoTani" Then %>
				<select id="selHanseihinZaikoTani" name="selHonbuZaikoTani" style="width: 160px">
					<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintHonbuZaikoTani) %>
				</select>
				<span id="lblHanseihinZaikoTani"></span>
				<% Else %>
				<select id="selHonbuZaikoTani" name="selHonbuZaikoTani" style="width: 160px" disabled>
					<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintHonbuZaikoTani) %>
				</select>
				<span id="lblHonbuZaikoTaniAlert" class="forMessage nodisp">※単価単位と在庫単位が異なります。ご注意ください。</span>
				<% End If %>
			</td>
			<%
		End Select
	Case "NewFurikaeTankaBeginDate"
		'*-- 新振替単価開始日
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDateString(apstrNewFurikaeTankaBeginDate) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtNewFurikaeTankaBeginDate_Y" name="txtNewFurikaeTankaBeginDate_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrNewFurikaeTankaBeginDate)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selNewFurikaeTankaBeginDate_M" name="selNewFurikaeTankaBeginDate_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrNewFurikaeTankaBeginDate)), "") %>
				</select>
				月
				<select id="selNewFurikaeTankaBeginDate_D" name="selNewFurikaeTankaBeginDate_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrNewFurikaeTankaBeginDate)), "") %>
				</select>
				日
				<span id="idNewFurikaeTankaBeginDate_Weekday">　</span>
				<img id="imgNewFurikaeTankaBeginDate_Calender" name="imgNewFurikaeTankaBeginDate_Calender" src="<%= G_CON_IMG_CALENDER %>"
				 class="point imgCalender img_button" alt="カレンダーを表示します"
				 /><img id="imgNewFurikaeTankaBeginDate_Calender_Disabled" src="<%= G_CON_IMG_CALENDER_DIS %>" class="img_button img_nodisp" style="vertical-align: middle;" />
			</td>
			<%
		End Select
	Case "HaisouBumon"
		'*-- 配送部門
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = apstrHaisouBumonName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selHaisouBumon" name="selHaisouBumon" style="width: 160px" onchange="asChangeHaisouBumon()">
				</select>
				<input type="hidden" id="selHaisouBumon_InitValue"    value="<% = apintHaisouBumonIdx %>">
				<input type="hidden" id="selHaisouBumon_FlagNoSelect" value="1">
				<input type="hidden" id="selHaisouBumon_ValueType"    value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="selHaisouBumon_ThisTenpoKubun" value="<% = G_CON_TENPO_KBN_HAISOU %>">
				<input type="hidden" id="selHaisouBumon_AddHaisouTenpo" value="1">
			</td>
			<%
		End Select
	Case "ChouriTani"
		'*-- 調理単位
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = apstrChouriTaniName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selChouriTani" name="selChouriTani" style="width: 160px">
					<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintChouriTani) %>
				</select>
			</td>
			<%
		End Select
	Case "ChouriRate"
		'*-- 調理倍率
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDecimal(apcurChouriRate, 3) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtChouriRate" name="txtChouriRate" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(apcurChouriRate, 3) %>" />
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "HaikiRate"
		'*-- 廃棄率
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDecimal(apcurHaikiRate, 1) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtHaikiRate" name="txtHaikiRate" class="txtNum4" maxlength="4" value="<% = afFormatDecimal(apcurHaikiRate, 1) %>" />
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "HanseihinUsableBeginDateFrom"
		'*-- 半製品取扱開始日
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDateString(apstrHanseihinUsableBeginDateFrom) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtHanseihinUsableBeginDateFrom_Y" name="txtHanseihinUsableBeginDateFrom_Y" class="txtNum4" maxlength="4" 
				    value="<% = cfIIF(apstrHanseihinUsableBeginDateFrom=P_CON_DATE_ALL_0,"",cfYear(afFormatDateString(apstrHanseihinUsableBeginDateFrom))) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selHanseihinUsableBeginDateFrom_M" name="selHanseihinUsableBeginDateFrom_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrHanseihinUsableBeginDateFrom)), "") %>
				</select>
				月
				<select id="selHanseihinUsableBeginDateFrom_D" name="selHanseihinUsableBeginDateFrom_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrHanseihinUsableBeginDateFrom)), "") %>
				</select>
				日
				<span id="idHanseihinUsableBeginDateFrom_Weekday">　</span>
				<img name="imgHanseihinUsableBeginDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
	Case "HanseihinUsableBeginDateTo"
		'*-- 半製品取扱終了日
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afFormatDateString(apstrHanseihinUsableBeginDateTo) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtHanseihinUsableBeginDateTo_Y" name="txtHanseihinUsableBeginDateTo_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrHanseihinUsableBeginDateTo)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selHanseihinUsableBeginDateTo_M" name="selHanseihinUsableBeginDateTo_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrHanseihinUsableBeginDateTo)), "") %>
				</select>
				月
				<select id="selHanseihinUsableBeginDateTo_D" name="selHanseihinUsableBeginDateTo_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrHanseihinUsableBeginDateTo)), "") %>
				</select>
				日
				<span id="idHanseihinUsableBeginDateTo_Weekday">　</span>
				<img name="imgHanseihinUsableBeginDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
	End Select
End Sub

Sub asCreateHtml_UseTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UseTab()
'*  機能概要    : 食材使用設定情報タブのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xIdx
%>
	<%
	Call asCreateHtml_MeisaiTabHeader("Use")
	%>
	
	<div id="idUseTab_SearchJyoken_Close">
		<table class="tblTabMeisai" style="margin-top: 15px;">
		<tr>
			<td class="common_search_cell_header cell_center">
				<table width="100%">
				<tr>
					<td width="200px">
						&nbsp
					</td>
					<td class="cell_center" style="color:white">店舗絞込条件</td>
					<td class="cell_right" width="200px">
						<img src="<% = P_CON_IMG_MOVE_SEARCH %>" name="imgMoveSearch" alt="絞込み条件に戻る" class="img_right img_button"
						 onclick="$('#idUseTab_SearchJyoken_Close').hide();$('#idUseTab_SearchJyoken_Open').show();" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	<div id="idUseTab_SearchJyoken_Open" class="nodisp">
		<table class="tblTabMeisai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="100px">
			<col width="120px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="4">
				店舗絞込条件
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				表示件数
			</td>
			<td class="cell_field">
				<select id="selDisplayCount" class="selNum2">
				<% For xIdx = 0 To UBound(aparrDisplayCount) %>
					<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
				<% Next %>
				</select>
			</td>
			<td class="cell_header2">
				食材使用選択
			</td>
			<td class="cell_field">
				<label for="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_SELECTED%>">
					<input type="radio" name="rdoShokuzaiUseSelect"
					 id="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_SELECTED%>"
					 value="<%=P_CON_SHOKUZAI_USE_SELECT_SELECTED%>"
					 <% = cfCompareToChecked(P_CON_SHOKUZAI_USE_SELECT_ALL, P_CON_SHOKUZAI_USE_SELECT_SELECTED) %>
					 />選択済
				</label>
				<label for="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_NONE%>">
					<input type="radio" name="rdoShokuzaiUseSelect"
					 id="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_NONE%>"
					 value="<%=P_CON_SHOKUZAI_USE_SELECT_NONE%>"
					 <% = cfCompareToChecked(P_CON_SHOKUZAI_USE_SELECT_ALL, P_CON_SHOKUZAI_USE_SELECT_NONE) %>
					 />未選択
				</label>
				<label for="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_ALL%>">
					<input type="radio" name="rdoShokuzaiUseSelect"
					 id="rdoShokuzaiUseSelect_<%=P_CON_SHOKUZAI_USE_SELECT_ALL%>"
					 value="<%=P_CON_SHOKUZAI_USE_SELECT_ALL%>"
					 <% = cfCompareToChecked(P_CON_SHOKUZAI_USE_SELECT_ALL, P_CON_SHOKUZAI_USE_SELECT_ALL) %>
					 />全て
				</label>
			</td>
		</tr>
		<% If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Then %>
		<tr>
			<td class="cell_header2">
				業態CD
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtUseTab_Meisai_CodeFrom" name="txtGyotaiCodeFrom" class="txtNum4" maxlength="4" value="" />
				　～　
				<input type="text" id="txtUseTab_Meisai_CodeTo" name="txtGyotaiCodeTo" class="txtNum4 txtDisabled" maxlength="4" value="" disabled />
				<label for="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_VALUE%>">
					<input type="radio" name="txtUseTab_Meisai_CodeMethod"
					 id="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_VALUE%>"
					 value="<%=P_CON_CODE_METHOD_VALUE%>"
					 onclick="$('#txtUseTab_Meisai_CodeTo').attr('disabled', 'disabled').addClass('txtDisabled')"
					 <% = cfCompareToChecked(P_CON_CODE_METHOD_VALUE, P_CON_CODE_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_RANGE%>">
					<input type="radio" name="txtUseTab_Meisai_CodeMethod"
					 id="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_RANGE%>"
					 value="<%=P_CON_CODE_METHOD_RANGE%>"
					 onclick="$('#txtUseTab_Meisai_CodeTo').removeAttr('disabled').removeClass('txtDisabled')"
					 <% = cfCompareToChecked(P_CON_CODE_METHOD_VALUE, P_CON_CODE_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				業態名
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtUseTab_Meisai_Name" name="txtGyotaiName" style="width:180px;" maxlength="20" value="">
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>"
					 value="<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_FUZZY_SEARCH) %>
					 />曖昧
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_EXACT_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_EXACT_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_EXACT_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_EXACT_MATCH) %>
					 />完全一致
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_PREFIX_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_PREFIX_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_PREFIX_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_PREFIX_MATCH) %>
					 />前方一致
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_SUFFIX_MATCH) %>
					 />後方一致
				</label>
			</td>
		</tr>
		<% Else %>
		<tr>
			<td class="cell_header2">
				店舗CD
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtUseTab_Meisai_CodeFrom" name="txtTenpoCodeFrom" class="txtNum4" maxlength="4" value="" />
				　～　
				<input type="text" id="txtUseTab_Meisai_CodeTo" name="txtTenpoCodeTo" class="txtNum4 txtDisabled" maxlength="4" value="" disabled />
				<label for="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_VALUE%>">
					<input type="radio" name="txtUseTab_Meisai_CodeMethod"
					 id="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_VALUE%>"
					 value="<%=P_CON_CODE_METHOD_VALUE%>"
					 onclick="$('#txtUseTab_Meisai_CodeTo').attr('disabled', 'disabled').addClass('txtDisabled')"
					 <% = cfCompareToChecked(P_CON_CODE_METHOD_VALUE, P_CON_CODE_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_RANGE%>">
					<input type="radio" name="txtUseTab_Meisai_CodeMethod"
					 id="txtUseTab_Meisai_CodeMethod_<%=P_CON_CODE_METHOD_RANGE%>"
					 value="<%=P_CON_CODE_METHOD_RANGE%>"
					 onclick="$('#txtUseTab_Meisai_CodeTo').removeAttr('disabled').removeClass('txtDisabled')"
					 <% = cfCompareToChecked(P_CON_CODE_METHOD_VALUE, P_CON_CODE_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				店舗名
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtUseTab_Meisai_Name" name="txtTenpoName" style="width:180px;" maxlength="20" value="">
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>"
					 value="<%=P_CON_NAME_METHOD_FUZZY_SEARCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_FUZZY_SEARCH) %>
					 />曖昧
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_EXACT_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_EXACT_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_EXACT_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_EXACT_MATCH) %>
					 />完全一致
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_PREFIX_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_PREFIX_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_PREFIX_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_PREFIX_MATCH) %>
					 />前方一致
				</label>
				<label for="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>">
					<input type="radio" name="rdoUseTab_Meisai_Method"
					 id="rdoUseTab_Meisai_Method_<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>"
					 value="<%=P_CON_NAME_METHOD_SUFFIX_MATCH%>"
					 <% = cfCompareToChecked(P_CON_NAME_METHOD_FUZZY_SEARCH, P_CON_NAME_METHOD_SUFFIX_MATCH) %>
					 />後方一致
				</label>
			</td>
		</tr>
		<% End If %>
		</table>
		
		<table class="tblTabMeisai" style="margin-top: 5px;">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSearch_UseTab" name="imgSearch" alt="検索" class="img_right img_button" onclick="asPageMove_UseTab_Meisai(this)" />
			</td>
			<td width="100px">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" name="imgClear" alt="クリア" class="img_right img_button" />
			</td>
		</tr>
		</table>
	</div>
	
	<div id="divUseTab_Meisai" style="height:auto;">
		<% Call asCreateHtml_UseTab_MeisaiList(apintMaxCount, aplngRcdNumber, apintShokuzaiUseCnt, aparrShokuzaiUseTbl, apintSearchResult) %>
	</div>
<%
End Sub

Sub asCreateHtml_UseTab_MeisaiList(ByVal vMaxCount, ByVal vRcdNumber, ByVal vRcdCount, ByVal vListTbl(), ByVal vSearchResult)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UseTab_MeisaiList()
'*  機能概要    : 食材使用設定情報タブ明細部のリストHTMLを出力する
'*  引数        : ByVal vMaxCount       : データ表示件数(IN)
'*              : ByVal vRcdNumber      : データレコード位置(IN)
'*              : ByVal vRcdCount       : データ数(IN)
'*              : ByVal vListTbl        : データリスト(IN)
'*              : ByVal vSearchResult   : データ検索結果(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Select Case vSearchResult
	Case BUTTON_NONE, BUTTON_NEXT, BUTTON_BACK, BUTTON_BOTH
		'明細HTMLを出力
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
		Exit Sub
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Exit Sub
	Case Else
		'NGメッセージ
		Call asCreateHtml_CreateMessageHtml(cfIIf(cfSystemRetryPossible(apintSearchResult), MSG_ERR001, MSG_ERR057))
		Exit Sub
	End Select
	
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xClass
	Dim xOnClick
	Dim xCode
	Dim xIdx
	' 現在ページ
	xPage = vRcdNumber/vMaxCount + 1
	' 総ページ数
	xPageMax = (vRcdCount + vMaxCount - 1) \ vMaxCount
	If vSearchResult = BUTTON_BACK Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If vSearchResult = BUTTON_NEXT Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div style="margin: 10px 60px; padding: 5px; width: 600px; height: 25px; text-align: center; color: red; border: 2px solid red">
	※業態もしくは店舗で選択されていない場合、その店舗ではこの食材は使用できません
</div>

<div id="divPageButtons">
	<table class="tblTabMeisai">
	<tr>
		<td width="90px">
			<% If apintReadOnly < 1 Then %>
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgUseTab_Meisai_SelectAll" class="img_button" alt="全選択"
			 onclick="$('#tblUseTab_MeisaiMain input.chkUseTab_MeisaiMain_Flg').attr('checked','checked');asToggleAll_UseTab_MeisaiMain_Flg(true);" />
			<% End If %>
		</td>
		<td width="90px">
			<% If apintReadOnly < 1 Then %>
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgUseTab_Meisai_SelectAllCancel" class="img_button" alt="全選択解除"
			 onclick="$('#tblUseTab_MeisaiMain input.chkUseTab_MeisaiMain_Flg').removeAttr('checked');asToggleAll_UseTab_MeisaiMain_Flg(false);" />
			<% End If %>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgUseTab_Meisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_UseTab_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgUseTab_Meisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_UseTab_Meisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selUseTab_Meisai_Page" class="selNum4" onchange="asPageMove_UseTab_Meisai(this);">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = vRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgUseTab_Meisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_UseTab_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgUseTab_Meisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_UseTab_Meisai(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selUseTab_Meisai_DisplayCount" class="selNum3" onchange="asPageMove_UseTab_Meisai(this);">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(vMaxCount, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidUseTab_Meisai_MaxCount"      value="<% = apintMaxCount %>" />
	<input type="hidden" id="hidUseTab_Meisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
	<input type="hidden" id="hidUseTab_Meisai_PageMax"       value="<% = xPageMax %>" />
    <input type="hidden" id="hidUseTab_Meisai_ShokuzaiUseSelect" value="<% = apintUseTab_ShokuzaiUseSelect %>" />
    <input type="hidden" id="hidUseTab_Meisai_CodeFrom"          value="<% = apintUseTab_CodeFrom %>" />
    <input type="hidden" id="hidUseTab_Meisai_CodeTo"            value="<% = apintUseTab_CodeTo %>" />
    <input type="hidden" id="hidUseTab_Meisai_Name"              value="<% = apstrUseTab_Name %>" />
    <input type="hidden" id="hidUseTab_Meisai_Method"            value="<% = apintUseTab_Method %>" />
</div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divUseTab_MeisaiMain" class="divMaisaiMain" width="100%">
	<table id="tblUseTab_MeisaiMain" class="tblTabMeisai tbl_radius tbl_shadow tbl_border">
		<col width="50px">
		<col width="100px">
		<col width="560px">
	<tr>
		<td class="cell_header2 cell_center">
			選択
		</td>
		<td class="cell_header2 cell_center">
			<% = cfIIf(apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI, "業態CD", "店舗CD") %>
		</td>
		<td class="cell_header2 cell_center">
			<% = cfIIf(apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI, "業態名", "店舗名") %>
		</td>
	</tr>
	<% For xIdx = 0 To UBound(vListTbl, 2)
		xClass = "cell_field cell_UseTab_Meisai_" & vListTbl(1, xIdx) & "_" & vListTbl(2, xIdx)
		If CInt(vListTbl(2, xIdx)) = 0 Then
			xClass = xClass & " cell_UseTab_Meisai_Gyotai"
			If CInt(vListTbl(4, xIdx)) * CInt(vListTbl(5, xIdx)) <> 1 Then
				xClass = xClass & " cell_field_no_use"
			Else
				xClass = xClass & " cell_field_gyotai"
			End If
			xCode = vListTbl(1, xIdx)
		Else
			xClass = xClass & " cell_UseTab_Meisai_Tenpo"
			xClass = xClass & " cell_UseTab_Meisai_" & vListTbl(1, xIdx)
			If CInt(vListTbl(4, xIdx)) * CInt(vListTbl(5, xIdx)) <> 1 Then
				xClass = xClass & " cell_field_no_use"
			End If
			xCode = vListTbl(2, xIdx)
		End If
		xOnClick = "asToggle_UseTab_MeisaiMain_Flg(this.checked, " & vListTbl(1, xIdx) & ", " & vListTbl(2, xIdx) & ");"
	%>
	<tr>
		<td class="<% = xClass %> cell_center">
			<% If apintReadOnly = 1 Then %>
			<% = cfIIf(CInt(vListTbl(4, xIdx)) = 1, "選択", "") %>
			<% Else %>
			<input type="checkbox" id="chkUseTab_MeisaiMain_Flg_<% = xIdx %>" class="chkUseTab_MeisaiMain_Flg"
			 value="<% = vListTbl(1, xIdx) & ":" & vListTbl(2, xIdx) %>"
			 <% = cfCompareToChecked(CInt(vListTbl(4, xIdx)), 1) %>
			 onclick="<% = xOnClick %>"
			 />
			<% End If %>
		</td>
		<% If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX And CInt(vListTbl(2, xIdx)) = 0 Then %>
		<td class="<% = xClass %> cell_left" colspan="2">
			(<% = cfHtmlEncode(xCode) %>) <% = cfHtmlEncode(vListTbl(3, xIdx)) %>
		</td>
		<% Else %>
		<td class="<% = xClass %> cell_right">
			<% = cfHtmlEncode(xCode) %>
		</td>
		<td class="<% = xClass %> cell_left">
			<% = cfHtmlEncode(vListTbl(3, xIdx)) %>
		</td>
		<% End If %>
	</tr>
	<% Next %>
	</table>
</div>

<%
End Sub

Sub asCreateHtml_RecipeTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RecipeTab()
'*  機能概要    : レシピ情報タブのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
	<%
	Call asCreateHtml_MeisaiTabHeader("Recipe")
	%>
	
	<table class="tblTabMeisai" style="margin-top: 5px;">
	<tr>
		<td>
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgRecipeReset" alt="入力リセット" class="img_right img_button" />
		</td>
	</tr>
	</table>
	
	<table class="tblTabMeisai" style="margin-top: 5px;">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ChouriTani')">
				調理単位
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("ChouriTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span>
				調理倍率
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("ChouriRate", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span>
				廃棄率
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HaikiRate", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	</table>
<%
End Sub

Sub asCreateHtml_HaisouTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HaisouTab()
'*  機能概要    : 配送部門情報タブのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
	<%
	Call asCreateHtml_MeisaiTabHeader("Haisou")
	%>
	
	<table class="tblTabMeisai" style="margin-top: 5px;">
	<tr>
		<td>
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgHaisouReset" alt="入力リセット" class="img_right img_button" />
		</td>
	</tr>
	</table>
	
	<table class="tblTabMeisai" style="margin-top: 10px;">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HaisouBumon')">
				配送部門
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HaisouBumon", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2 cell_center" colspan="2">
			本部発注情報
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			配送パターン
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HonbuHaisouPatternCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<% If apintHaisouPatternCnt > 0 Then %>
	<tr>
		<td class="cell_header2">
			追加配送パターン
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HonbuOptionalHaisouPattern", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
				発注単位
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HonbuHacchuTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
				発注入数
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HonbuHacchuIrisu", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ZaikoTani')">
				在庫単位（単価単位）
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("HonbuZaikoTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<% If apintReadOnly = 1 Then %>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTankaBeginDate')">
				<span class="tanka_new">新</span>振替単価開始日
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("NewFurikaeTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'OldFurikaeTanka')">
				振替単価
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("OldFurikaeTanka", P_CON_HTML_TYPE_READ_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2 cell_header_tanka">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTanka')">
				<span class="tanka_new">新</span>振替単価
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("NewFurikaeTanka", P_CON_HTML_TYPE_READ_ONLY, 1)
		%>
	</tr>
	<% End If %>
	</table>
	<% If apintReadOnly = 0 Then %>
	<table class="tblTabMeisai nodisp" id="tblHaisou_BaikaRefer">
	<colgroup>
		<col width="150px">
		<col width="200px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2">
			本部売価
		</td>
		<td class="cell_field">
			<span id="idHaisou_OldHonbuBaika"><% = afFormatKingaku(apcurOldHonbuBaika) %></span>
		</td>
		<td class="cell_header2">
			店舗売価
		</td>
		<td class="cell_field">
			<span id="idHaisou_OldTenpoBaika"><% = afFormatKingaku(apcurOldTenpoBaika) %></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header2 cell_header_tanka">
			本部<span class="tanka_new">新</span>売価
		</td>
		<td class="cell_field">
			<span id="idHaisou_NewHonbuBaika"><% = afFormatKingaku(apcurNewHonbuBaika) %></span>
		</td>
		<td class="cell_header2 cell_header_tanka">
			店舗<span class="tanka_new">新</span>売価
		</td>
		<td class="cell_field">
			<span id="idHaisou_NewTenpoBaika"><% = afFormatKingaku(apcurNewTenpoBaika) %></span>
		</td>
	</tr>
	</table>
	<table class="tblTabMeisai nodisp" id="tblHaisou_GenkaRefer">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2">
			半製品原価
		</td>
		<td class="cell_field">
			<span id="idHaisou_OldHanseihinGenka"><% = afFormatKingaku(apcurOldHanseihinGenka) %></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header2 cell_header_tanka">
			<span class="tanka_new">新</span>半製品原価
		</td>
		<td class="cell_field">
			<span id="idHaisou_NewHanseihinGenka"><% = afFormatKingaku(apcurNewHanseihinGenka) %></span>
		</td>
	</tr>
	</table>
	<table class="tblTabMeisai">
	<colgroup>
		<col width="150px">
		<col width="200px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTankaBeginDate')">
				<span class="tanka_new">新</span>振替単価開始日
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("NewFurikaeTankaBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
		%>
	</tr>
	<tr>
		<td class="cell_header2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'OldFurikaeTanka')">
				振替単価
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("OldFurikaeTanka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		Call asCreateHtml_TableCell_MainTab("OldFurikaeTankaTekiyouKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	<tr>
		<td class="cell_header2 cell_header_tanka">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTanka')">
				<span class="tanka_new">新</span>振替単価
			</span>
		</td>
		<%
		Call asCreateHtml_TableCell_MainTab("NewFurikaeTanka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		Call asCreateHtml_TableCell_MainTab("NewFurikaeTankaTekiyouKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
		%>
	</tr>
	</table>
	<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiTabHeader(ByVal vTabKey)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiTabHeader()
'*  機能概要    : 明細タブのヘッダ部HTMLを出力する
'*  引数        : ByVal vTabKey : （"Use" or "Recipe" or "Haisou"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xblnCurrentFlg
Dim xColSpan
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode <> DATA_INS_INS Then
		xblnCurrentFlg = True
		xColSpan = 2
	Else
		xblnCurrentFlg = False
		xColSpan = 1
	End If
%>
	<table class="tblTabMeisai">
	<colgroup>
		<col width="150px">
		<col width="*">
		<% If xblnCurrentFlg Then %>
		<col width="250px">
		<% End If %>
	</colgroup>
	<tr>
		<td class="cell_header2">
			企業食材コード
		</td>
		<td class="cell_field" colspan="<% = xColSpan %>">
			<span id="lblKigyoShokuzaiCd_<% = vTabKey %>"><% = apstrKigyoShokuzaiCd %></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			企業食材名称
		</td>
		<td class="cell_field">
			<span id="lblKigyoShokuzaiName_<% = vTabKey %>"><% = apstrKigyoShokuzaiName %></span>
		</td>
		<% If xblnCurrentFlg Then %>
		<td class="cell_field cell_field_current">
			<% = apstrOldKigyoShokuzaiName %>
		</td>
		<% End If %>
	</tr>
	<tr>
		<td class="cell_header2">
			企業食材ｶﾅ名称
		</td>
		<td class="cell_field">
			<span id="lblKigyoShokuzaiKanaName_<% = vTabKey %>"><% = apstrKigyoShokuzaiKanaName %></span>
		</td>
		<% If xblnCurrentFlg Then %>
		<td class="cell_field cell_field_current">
			<% = apstrOldKigyoShokuzaiKanaName %>
		</td>
		<% End If %>
	</tr>
	<tr>
		<td class="cell_header2">
			半製品区分
		</td>
		<td class="cell_field" colspan="<% = xColSpan %>">
			<span id="lblHanseihinKubunName_<% = vTabKey %>"><% = afGetHanseihinKubunName(apintHanseihinKubun) %></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			単価単位（在庫単位）
		</td>
		<td class="cell_field" colspan="<% = xColSpan %>">
			<span id="lblTankaTani_<% = vTabKey %>"><% = apstrTankaTaniName %></span>
		</td>
	</tr>
	</table>
	
	<% If xblnCurrentFlg Then %>
	<table width="100%" style="margin-top: 10px;">
	<colgroup>
		<col width="200px">
		<col width="*">
		<col width="*">
		<col width="200px">
	</colgroup>
	<tr>
		<td>&nbsp;</td>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_current" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then %>
		<td>
			： 承認が必要な項目の現状の設定情報
		</td>
		<% Else %>
		<td>
			： 業者（仕入先）での設定情報
		</td>
		<% End If %>
		<td>&nbsp;</td>
	</tr>
	</table>
	<% End If %>
<%
End Sub

Function afGetCellFieldClass(ByVal vKey, ByVal vNew, ByVal vCurrent)
'************************************************************************
'*  関数名      : Function afGetCellFieldClass
'*  機能概要    : フィールド用のclass名の取得処理
'*  引数        : ByVal vKey      : 項目指定用キー
'*              : ByVal vNew      : 値１(IN)
'*              : ByVal vCurrent  : 値２(IN)
'*  戻り値      : フィールド用のclass名
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
	Case P_CON_SHORI_MODE_CONFIRM
		Select Case apintBefore_ShoriMode
		Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
			'続行
		Case Else
			afGetCellFieldClass = "cell_field"
			Exit Function
		End Select
	Case Else
		afGetCellFieldClass = "cell_field"
		Exit Function
	End Select
	
	If vNew = vCurrent Then
		afGetCellFieldClass = "cell_field"
	Else
		Select Case vKey
		Case "HacchuTani", "HacchuTani_2", "HacchuTani_3", _
			 "HacchuIrisu", "HacchuIrisu_2", "HacchuIrisu_3"	'発注単位・発注入数
			afGetCellFieldClass = "cell_field cell_field_attention"
		Case Else
			afGetCellFieldClass = "cell_field cell_field_change"
		End Select
	End If
	
End Function
%>
