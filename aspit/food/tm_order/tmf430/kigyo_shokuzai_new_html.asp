<!-- kigyo_shokuzai_new_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_KigyoShokuzaiNew()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoShokuzaiNew()
'*  機能概要    : 企業食材マスタ(新規登録)画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xIdx
%>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 食材名称登録ルールの内容表示部
'--------------------------------------------------
%>
<table id="idShokuzaiNamingRule" class="tblShokuzaiNamingRule nodisp">
<tr>
	<td valign="top" id="idRuleInfomation">
		<%
		Call asCreateHtml_RuleInfomation()
		%>
	</td>
</tr>
</table>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
<form name="frmMeisai" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<div id="divTab">
		<table width="160px" class="tbl_TabHead" id="tab_Main">
		<tr>
			<td class="cell_tab cell_tab_on cell_center cell_tab" id="cellMain" nowrap>基本情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Use">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellUse" nowrap>食材使用設定情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Recipe">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellRecipe" nowrap>レシピ情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Haisou">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellHaisou" nowrap>配送部門情報</td>
		</tr>
		</table>
		<table width="770px" style="clear:both;">
		<tr>
			<td style="height: 5px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>
	<%'基本設定タブ--------------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divMain">
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiNew()
		%>
		
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<% If apblnEnableShokuzaiOyaCd Then %>
			<col width="330px">
			<col width="120px">
			<% End If %>
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材コード(13桁まで)
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<% If apblnEnableShokuzaiOyaCd Then %>
			<td class="cell_header2 cell_ShokuzaiOyaCd">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiOyaCd')">
					食材親コード
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiOyaCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DaiBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChuBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShiireKubun')">
					仕入区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShiireKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'KeihiKubun')">
					経費区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KeihiKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
	    <%If apintUseSafetyFoodKubun = 1 Then %>
	    <tr>
			<td class="cell_header2 cell_HanseihinKubun_Shokuzai">
				商品情報管理区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinInfoKanriKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
	    <%End If %>
		<tr>
			<td class="cell_header2">
				<span>
					棚番
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TanabanKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShohinKubun')">
					PB/NB区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<% If apintSpecialFormatKubun = 1 Or apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span>
					自社管理項目
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("JishaKanriKoumoku", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<% End If %>
		<% If apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'LossKanriTaishoKubun')">
					ロス管理対象区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("LossKanriTaishoKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
		<% End If %>
        <% If apintKowakeNyuryokuRiyouKubun = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then %>
        <tr class="trHanseihinKubun_Shokuzai">
			<td class="cell_header2">
				<span>
					小分け対象区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KowakeTaishoKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apblnEnableShokuzaiOyaCd, 3, 1))
			%>
		</tr>
        <% End If %>
		</table>
		
		<%'基本設定タブ（業者食材情報）--------------------------------------------------------------------------%>
		<table class="tblTabMeisai tblHanseihinKubun_Shokuzai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				仕入先
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Shiiresaki", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材コード(13桁まで)
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KikakuName", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KikakuKanaName", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HaisouPatternCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr id="trOptionalHaisouPattern" class="nodisp">
			<td class="cell_header2">
				　追加配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OptionalHaisouPattern", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateFrom", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱終了日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateTo", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		</table>
		
		<%'基本設定タブ（売価関連情報）--------------------------------------------------------------------------%>
		<table id="tblTanka" class="tblTabMeisai tblHanseihinKubun_Shokuzai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2" style="height:36px">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center cell_tanka1" id="idTankaHeader1" width="219px">
				<div id="divTanka0Header" class="nodisp">単価設定</div>
				<div id="divTanka1Header" class="nodisp">
					<table width="100%">
					<tr>
						<td width="80px">&nbsp;</td>
						<td class="lblHeader">単価１</td>
						<td width="80px"><img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka2" name="imgAddTanka2" alt="単価追加" class="img_right img_button" /></td>
					</tr>
					</table>
				</div>
			</td>
			<td class="cell_header2 cell_center cell_tanka2 nodisp" id="idTankaHeader2" width="219px">
				<table width="100%">
				<tr>
					<td width="80px"><img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka2" name="imgDeleteTanka2" alt="単価削除" class="img_left img_button" /></td>
					<td class="lblHeader">単価２</td>
					<td width="80px"><img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka3" name="imgAddTanka3" alt="単価追加" class="img_right img_button" /></td>
				</tr>
				</table>
			</td>
			<td class="cell_header2 cell_center cell_tanka3 nodisp" id="idTankaHeader3" width="219px">
				<table width="100%">
				<tr>
					<td width="80px"><img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka3" name="imgDeleteTanka3" alt="単価削除" class="img_left img_button" /></td>
					<td class="lblHeader">単価３</td>
					<td width="80px">&nbsp;</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2" rowspan="2">
				店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoTankaTekiyouKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldTenpoTankaTekiyouKubun_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("OldTenpoTankaTekiyouKubun_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTankaBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<td class="cell_field cell_tanka2 nodisp">
			</td>
			<td class="cell_field cell_tanka3 nodisp">
			</td>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				本部<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka" rowspan="2">
				店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoTankaTekiyouKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewTenpoTankaTekiyouKubun_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("NewTenpoTankaTekiyouKubun_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
					発注単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("HacchuTani_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("HacchuTani_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiBikou')">
					備考(全角50文字まで)
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TankaTani')">
					単価単位（在庫単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TankaTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DecimalHacchu')">
					小数発注
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DecimalHacchu", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				消費税区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TaxKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					発注区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					物流区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ButsuryuKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuchiKubun')">
					諸口区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuchiKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'SoubahinKubun')">
					相場品区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("SoubahinKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		</table>
		
		<%'基本設定タブ（半製品情報）----------------------------------------------------------------------------%>
		<table class="tblTabMeisai tblHanseihinKubun_Hanseihin" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center" colspan="2">
				半製品情報
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>半製品開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHanseihinGenka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				<span class="tanka_new">新</span>半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinGenka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ZaikoTani')">
					在庫単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinZaikoTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<%If apintHanseihinUsableDateDisp Then%>
		<tr>
			<td class="cell_header2">
				<span>取扱開始日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateFrom", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>取扱終了日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateTo", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<%End If%>
		</table>
		
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiNew()
		%>
	</div>
	<%'基本設定タブ------------------------------------------------------------------------------------------ここまで%>
	
	<%'食材使用設定情報タブ------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divUse">
		<%
		Call asCreateHtml_UseTab()
		%>
	</div>
	<%'食材使用設定情報タブ----------------------------------------------------------------------------------ここまで%>
	
	<%'レシピ情報タブ------------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divRecipe">
		<%
		Call asCreateHtml_RecipeTab()
		%>
	</div>
	<%'レシピ情報タブ----------------------------------------------------------------------------------------ここまで%>
	
	<%'配送部門情報タブ----------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divHaisou">
		<%
		Call asCreateHtml_HaisouTab()
		%>
	</div>
	<%'配送部門情報タブ--------------------------------------------------------------------------------------ここまで%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmMeisai" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'処理判断用hidden項目%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_CONFIRM %>" />
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" value="<% = apintDefault_ShoriMode %>" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" />
	<%'引継用hidden項目%>
	<%Call asCreateHtml_ModuleCommonHidden()%>
</form>
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
Call asCreateHtml_OptionalHaisouPatternLayer
'食材情報検索レイヤー用
Call csCreateKigyoShokuzai_tmf420_SearchLayerHtml_Param(False)
%>

<%
End Sub

Sub asCreateHtml_ButtonTable_KigyoShokuzaiNew()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoShokuzaiNew()
'*  機能概要    : 企業食材マスタ(新規登録)画面のボタンテーブルのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	If apintReadOnly < 1 Then
%>
		<table class="tblTabMeisai" style="margin: 1px;">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" />
			</td>
		</tr>
		</table>
<%
	End If
End Sub
%>
