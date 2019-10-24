<!-- kigyo_shokuzai_shokuzai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_KigyoShokuzaiShokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoShokuzaiShokuzai()
'*  機能概要    : 企業食材マスタ(食材)画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xBaikaTableStyle
	Dim xintColSpan
	Dim xKigyoEditable
	Dim xIdx
	
	xBaikaTableStyle = ""
	xintColSpan = 3
	If apblnUseNKaKubun Then
		If apblnEnableTanka_2 And apblnEnableTanka_3 Then
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_3
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_3
			End If
			xintColSpan = 7
		ElseIf apblnEnableTanka_2 Or apblnEnableTanka_3 Then
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_2
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_2
			End If
			xintColSpan = 5
		Else
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_1
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_1
			End If
		End If
	End If
	xKigyoEditable = Not(apRegistRule.IsUpdateShiiresakiOnly)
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
<% If apintReadOnly = 0 Then %>
<table id="idShokuzaiNamingRule" class="tblShokuzaiNamingRule nodisp">
<tr>
	<td valign="top" id="idRuleInfomation">
		<%
		Call asCreateHtml_RuleInfomation()
		%>
	</td>
</tr>
</table>
<% End If %>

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
		<table width="740px" style="clear:both;">
		<tr>
			<td style="height: 5px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>
	<%'基本設定タブ--------------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divMain">
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiShokuzai()
		%>
		
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<% If apblnEnableShokuzaiOyaCd Then %>
			<col width="200px">
			<col width="120px">
			<% End If %>
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材コード
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If apblnEnableShokuzaiOyaCd Then %>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiOyaCd')">
					食材親コード
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiOyaCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<% End If %>
		</tr>
		</table>
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
			<col width="250px">
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinKubun", P_CON_HTML_TYPE_READ_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateFrom", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateFrom %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱終了日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateTo", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateTo %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DaiBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChuBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShiireKubun')">
					仕入区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShiireKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'KeihiKubun')">
					経費区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KeihiKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
	    <%If apintUseSafetyFoodKubun = 1 Then %>
	    <tr>
			<td class="cell_header2 cell_HanseihinKubun_Shokuzai">
				商品情報管理区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinInfoKanriKubun", cfIIf((apRegistRule.IsShohinInfoKanriUpdateShiiresakiOnly or apRegistRule.IsUpdateShiiresakiOnly) ,P_CON_HTML_TYPE_READ_ONLY,P_CON_HTML_TYPE_EDITABLE_ONLY), 2)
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
			Call asCreateHtml_TableCell_MainTab("TanabanKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShohinKubun')">
					PB/NB区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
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
			Call asCreateHtml_TableCell_MainTab("JishaKanriKoumoku", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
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
			Call asCreateHtml_TableCell_MainTab("LossKanriTaishoKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			%>
		</tr>
		<% End If %>
        <% If apintKowakeNyuryokuRiyouKubun = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then %>
        <tr>
			<td class="cell_header2">
				<span>
					小分け対象区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KowakeTaishoKubun", cfIIf((apRegistRule.IsShohinInfoKanriUpdateShiiresakiOnly or apRegistRule.IsUpdateShiiresakiOnly) ,P_CON_HTML_TYPE_READ_ONLY,P_CON_HTML_TYPE_EDITABLE_ONLY), 2)
			%>
		</tr>
        <% End If %>
		</table>
		
		<%'基本設定タブ（業者食材情報）--------------------------------------------------------------------------%>
		<table class="tblTabMeisai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				仕入先
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Shiiresaki", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材コード(13桁まで)
			</td>
			<%
			If xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材名称
			</td>
			<%
			If xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiName", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材ｶﾅ名称
			</td>
			<%
			If xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格
			</td>
			<%
			If xKigyoEditable And apblnEnableKikaku Then
				Call asCreateHtml_TableCell_MainTab("KikakuName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("KikakuName", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格ｶﾅ名称
			</td>
			<%
			If xKigyoEditable And apblnEnableKikaku Then
				Call asCreateHtml_TableCell_MainTab("KikakuKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("KikakuKanaName", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				配送パターン
			</td>
			<%
			If xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				Call asCreateHtml_TableCell_MainTab("HaisouPatternCd", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("HaisouPatternCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<% If (apblnExistHacchuControl And xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB) Or apstrOptionalHaisouPatternName <> "" Then %>
		<tr id="trOptionalHaisouPattern" class="nodisp">
			<td class="cell_header2">
				　追加配送パターン
			</td>
			<%
			If xKigyoEditable And apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				Call asCreateHtml_TableCell_MainTab("OptionalHaisouPattern", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			Else
				Call asCreateHtml_TableCell_MainTab("OptionalHaisouPattern", P_CON_HTML_TYPE_READ_ONLY, 1)
			End If
			%>
		</tr>
		<% End If %>
		</table>
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiShokuzai()
		%>
		
		<%'基本設定タブ（売価関連情報）--------------------------------------------------------------------------%>
		<table id="tblTanka" class="<% = cfIIf(apblnUseNKaKubun, "", "tblTabMeisai") %>" style="<% = xBaikaTableStyle %>;">
		<colgroup>
			<col width="150px">
			<% If apblnUseNKaKubun Then %>
			<%		If apintReadOnly = 0 Then %>
			<col width="220px">
			<col width="110px">
			<col width="220px">
			<col width="110px">
			<col width="220px">
			<col width="110px">
			<%		Else %>
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<%		End If %>
			<% Else %>
			<col width="*">
			<col width="250px">
			<% End If %>
		</colgroup>
		<% If apblnUseNKaKubun Then %>
		<tr>
			<td class="cell_header2" style="height:36px">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center cell_tanka1" id="idTankaHeader1" colspan="2">
				<table width="100%">
				<tr>
					<td width="80px">&nbsp;</td>
					<td class="lblHeader">単価１</td>
					<td width="80px">
						<% If apintReadOnly = 0 Then %>
						<img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka2" name="imgAddTanka2" alt="単価追加" class="img_right img_button<% = cfIIf(apblnEnableTanka_2, " nodisp", "") %>" />
						<% End If %>
					</td>
				</tr>
				</table>
			</td>
			<td class="cell_header2 cell_center cell_tanka2<% = cfIIf(apblnEnableTanka_2, "", " nodisp") %>" id="idTankaHeader2" colspan="2">
				<table width="100%">
				<tr>
					<td width="80px">
						<% If apintReadOnly = 0 Then %>
						<img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka2" name="imgDeleteTanka2" alt="単価削除" class="img_left img_button" />
						<% End If %>
					</td>
					<td class="lblHeader">単価２</td>
					<td width="80px">
						<% If apintReadOnly = 0 Then %>
						<img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka3" name="imgAddTanka3" alt="単価追加" class="img_right img_button<% = cfIIf(apblnEnableTanka_3, " nodisp", "") %>" />
						<% End If %>
					</td>
				</tr>
				</table>
			</td>
			<td class="cell_header2 cell_center cell_tanka3<% = cfIIf(apblnEnableTanka_3, "", " nodisp") %>" id="idTankaHeader3" colspan="2">
				<table width="100%">
				<tr>
					<td width="80px">
						<% If apintReadOnly = 0 Then %>
						<img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka3" name="imgDeleteTanka3" alt="単価削除" class="img_left img_button" />
						<% End If %>
					</td>
					<td class="lblHeader">単価３</td>
					<td width="80px">&nbsp;</td>
				</tr>
				</table>
			</td>
		</tr>
		<% Else %>
		<tr>
			<td class="cell_header2 cell_center" style="height:36px" colspan="3">
				<div id="divTanka0Header">単価設定</div>
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2" style="height:48px">
				店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun) %>）
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_2) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_2) %>）
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_3) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_3) %>）
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTankaBeginDate", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = apstrCurrent_NewTankaBeginDate %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<td class="cell_field cell_tanka2">
			</td>
			<td class="cell_field cell_field_current cell_tanka2">
			</td>
			<td class="cell_field cell_tanka3">
			</td>
			<td class="cell_field cell_field_current cell_tanka3">
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				本部<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka" style="height:48px">
				店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun) %>）
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_2) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_2) %>）
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_3) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_3) %>）
			</td>
			<% End If %>
		</tr>
		<% If apintReadOnly < 1 Then %>
		<%		If apblnUseNKaKubun Then %>
		<tr id="Edit_Header" class="nodisp">
			<td class="cell_header2 cell_center" colspan="7" style="height:28px">
				<table width="100%">
				<tr>
					<td width="20%">
						<img src="<% = P_CON_IMG_BTN_EDIT_TANKA %>" name="imgEditTanka" id="imgEditTanka" alt="単価変更" class="img_left img_button" style="height:20px" />
					</td>
					<td class="cell_center">
						<span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							食材単価変更支援
						</span>
					</td>
					<td width="20%">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr id="Reflect_Header" class="nodisp">
			<td class="cell_header2" style="height:28px">
				<span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
					食材単価変更支援
				</span>
			</td>
			<td class="cell_header2 cell_center cell_tanka1" colspan="2">
				<img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_1 %>" id="imgReflectTanka_1" name="imgReflectTanka_1" alt="単価１変更反映" class="img_button" style="height:20px" />
			</td>
			<td class="cell_header2 cell_center cell_tanka2" colspan="2">
				<img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_2 %>" id="imgReflectTanka_2" name="imgReflectTanka_2" alt="単価２変更反映" class="img_button" style="height:20px" />
			</td>
			<td class="cell_header2 cell_center cell_tanka3" colspan="2">
				<img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_3 %>" id="imgReflectTanka_3" name="imgReflectTanka_3" alt="単価３変更反映" class="img_button" style="height:20px" />
			</td>
		</tr>
		<tr id="Modify_Header" class="nodisp">
			<td class="cell_header2" style="height:28px">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center cell_tanka1" colspan="2">
				単価１
			</td>
			<td class="cell_header2 cell_center cell_tanka2" colspan="2">
				単価２
			</td>
			<td class="cell_header2 cell_center cell_tanka3" colspan="2">
				単価３
			</td>
		</tr>
		<%		Else %>
		<tr id="Edit_Header" class="nodisp">
			<td class="cell_header2 cell_center" colspan="<% = xintColSpan %>" style="height:28px">
				<table width="100%">
				<tr>
					<td width="20%">
						<img src="<% = P_CON_IMG_BTN_EDIT_TANKA %>" name="imgEditTanka" id="imgEditTanka" alt="単価変更" class="img_left img_button" style="height:20px" />
					</td>
					<td class="cell_center">
						<span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							食材単価変更支援
						</span>
					</td>
					<td width="20%">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr id="Reflect_Header" class="nodisp">
			<td class="cell_header2 cell_center" colspan="<% = xintColSpan %>" style="height:28px">
				<table width="100%">
				<tr>
					<td width="20%">
					</td>
					<td class="cell_center">
						<span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							食材単価変更支援
						</span>
					</td>
					<td width="20%">
						<img src="<% = P_CON_IMG_BTN_REFLECT_TANKA %>" name="imgReflectTanka" alt="単価変更反映" class="img_right img_button" style="height:20px" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr id="Modify_Header" class="nodisp">
			<td class="cell_header2 cell_center" colspan="<% = xintColSpan %>" style="height:28px">
				<table width="100%">
				<tr>
					<td width="20%">
					</td>
					<td class="cell_center">
						<span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							食材単価変更支援
						</span>
					</td>
					<td width="20%">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<%		End If %>
		<tr class="Edit_Baika nodisp">
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Edit_NewTankaBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			If apblnUseNKaKubun Then
			%>
			<td class="cell_field cell_tanka2" colspan="2">
			</td>
			<td class="cell_field cell_tanka3" colspan="2">
			</td>
			<%
			End If
			%>
		</tr>
		<tr class="Edit_Baika nodisp">
			<td class="cell_header2 cell_header_tanka">
				<span class="tanka_new">新</span>本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Edit_NewHonbuBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			If apblnUseNKaKubun Then
				Call asCreateHtml_TableCell_MainTab("Edit_NewHonbuBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
				Call asCreateHtml_TableCell_MainTab("Edit_NewHonbuBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			End If
			%>
		</tr>
		<tr class="Edit_Baika nodisp">
			<td class="cell_header2 cell_header_tanka" style="height:56px">
				<span class="tanka_new">新</span>店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Edit_NewTenpoBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			If apblnUseNKaKubun Then
				Call asCreateHtml_TableCell_MainTab("Edit_NewTenpoBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
				Call asCreateHtml_TableCell_MainTab("Edit_NewTenpoBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			End If
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				前回本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				前回店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				前回<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = apstrCurrent_PrevNewTankaBeginDate %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<td class="cell_field cell_tanka2">
			</td>
			<td class="cell_field cell_field_current cell_tanka2">
			</td>
			<td class="cell_field cell_tanka3">
			</td>
			<td class="cell_field cell_field_current cell_tanka3">
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				前回本部<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				前回店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_3) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
					発注単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuTani", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = apstrCurrent_HacchuTaniName %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuTani_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = apstrCurrent_HacchuTaniName_2 %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuTani_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = apstrCurrent_HacchuTaniName_3 %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu, 3) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_2, 3) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_3, 3) %>
			</td>
			<% End If %>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiBikou')">
					備考(全角50文字まで)
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka1">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou) %>
			</td>
			<% If apblnUseNKaKubun Then %>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_2", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka2">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_2) %>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_3", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current cell_tanka3">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_3) %>
			</td>
			<% End If %>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TankaTani')">
					単価単位（在庫単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TankaTani", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_TankaTaniName %>
			</td>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DecimalHacchu')">
					小数発注
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DecimalHacchu", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetDecimalHacchuName(apintCurrent_DecimalHacchu) %>
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				消費税区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TaxKubun", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetTaxKubunName(apintCurrent_TaxKubun) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					発注区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuKubun", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetHacchuKubunName(apintCurrent_HacchuKubun) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					物流区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ButsuryuKubun", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetButsuryuKubunName(apintCurrent_ButsuryuKubun) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuchiKubun')">
					諸口区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuchiKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetShokuchiKubunName(apintCurrent_ShokuchiKubun) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'SoubahinKubun')">
					相場品区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("SoubahinKubun", P_CON_HTML_TYPE_READ_EDITABLE, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afGetSoubahinKubunName(apintCurrent_ShokuchiKubun, apintCurrent_SoubahinKubun) %>
			</td>
		</tr>
		</table>
		
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiShokuzai()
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
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" value="<% = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI %>" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" />
	<%'引継用hidden項目%>
	<%Call asCreateHtml_ModuleCommonHidden()%>
</form>
</div>
<form name="frmOpenRegistGyoshaShokuzai" action="./default.asp" method="POST" target="WindowConfig" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'処理判断用hidden項目%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI %>" />
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" />
	<%'引継用hidden項目%>
	<input type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>" />
	<input type="hidden" name="hidShokuzaiId" value="<% = aplngShokuzaiId %>" />
	<input type="hidden" name="hidShokuzaiStatus" value="<% = apintShokuzaiStatus %>" />
	<input type="hidden" name="hidTankaFlg" value="<% = apintTankaFlg %>" />
	<input type="hidden" name="hidReadOnly" value="<% = apintReadOnly %>" />
	<input type="hidden" name="hidDataMode" />
	<input type="hidden" name="hidKigyoShokuzaiCd" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidShiiresakiCd" />
	<input type="hidden" name="hidGyoshaShokuzaiCd" />
</form>
<form name="frmOpenSettingShiiresaki" action="<% = P_CON_SETTING_SHIIRESAKI_URL %>" method="POST" target="WindowConfig" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidKigyoCD"    value="<% = aplngKigyoCd %>" />
	<input type="hidden" name="hidSyokuzaiCD" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidSyokuzaiID" value="<% = aplngShokuzaiId %>" />
</form>
<form name="frmOpenRegistShohinInfo" action="<% = P_CON_REGIST_SHOHININFO_URL %>" method="POST" target="WindowShohinInfo" onsubmit="return false">
	<input type="hidden" name="HyojiFlg"        value="<% = apstrRegistShohinInfo_HyojiFlg %>" />
	<input type="hidden" name="GyosyaCd"        value="<% = apstrRegistShohinInfo_GyosyaCd %>" />
	<input type="hidden" name="MakerCd"         value="<% = apstrRegistShohinInfo_MakerCd %>" />
	<input type="hidden" name="MakerPrvCd"      value="<% = apstrRegistShohinInfo_MakerPrvCd %>" />
	<input type="hidden" name="CmGoodsCd"       value="<% = apstrRegistShohinInfo_CmGoodsCd %>" />
	<input type="hidden" name="hidITFCode"      value="<% = apstrRegistShohinInfo_hidITFCode %>" />
	<input type="hidden" name="GCd"             value="<% = aplngShiiresakiCd %>" />
	<input type="hidden" name="GSyokuzaiCd"     value="<% = apstrGyoshaShokuzaiCd %>" />
</form>
<form name="frmOpenShowShohinInfo" action="<% = P_CON_SHOW_SHOHININFO_URL %>" method="POST" target="WindowShohinInfo" onsubmit="return false">
	<input type="hidden" name="HyojiFlg"        value="2" />
	<input type="hidden" name="GyosyaCd"        value="<% = apstrShowShohinInfo_GyosyaCd %>" />
	<input type="hidden" name="MakerCd"         value="<% = apstrShowShohinInfo_MakerCd %>" />
	<input type="hidden" name="MakerPrvCd"      value="<% = apstrShowShohinInfo_MakerPrvCd %>" />
	<input type="hidden" name="CmGoodsCd"       value="<% = apstrShowShohinInfo_CmGoodsCd %>" />
	<input type="hidden" name="hidITFCode"      value="<% = apstrShowShohinInfo_hidITFCode %>" />
	<input type="hidden" name="GCd"             value="<% = aplngShiiresakiCd %>" />
	<input type="hidden" name="GSyokuzaiCd"     value="<% = apstrGyoshaShokuzaiCd %>" />
	<input type="hidden" name="hidflgSecretHin"  value="<% = apintShowShohinInfo_FlgSecretHin %>" />
	<input type="hidden" name="hidflgSecretKak"  value="<% = apintShowShohinInfo_FlgSecretKak %>" />
</form>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
Call asCreateHtml_OptionalHaisouPatternLayer
%>

<%
End Sub

Sub asCreateHtml_ButtonTable_KigyoShokuzaiShokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ButtonTable_KigyoShokuzaiShokuzai()
'*  機能概要    : 企業食材マスタ(食材)画面のボタンテーブルのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
		<table class="tblTabMeisai" style="margin: 1px;">
		<colgroup>
			<col width="200px">
			<col width="*">
			<col width="*">
			<col width="*">
			<col width="200px">
		</colgroup>
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_MODIFY_DATA %>" name="imgModifyData" alt="データ修正" class="img_left img_hidden img_button" />
			</td>
			<td>&nbsp;</td>
			<td>
				<table height="16px"><tr><td class="cell_field cell_field_current" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
			</td>
			<td>
				： 業者（仕入先）での設定情報
			</td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" />
			</td>
		</tr>
		</table>
<%
End Sub
%>
