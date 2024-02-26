<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:730px; padding:10px;">
	<table>
	<colgroup>
		<col width="100px" />
		<col width="130px" />
		<col width="130px" />
		<col width="100px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン仕入先CD</td>
		<td>
			<% = aplngLogonShiiresakiCd %>
		</td>
	</tr>
	<tr>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
		<td>ログオン営業所CD</td>
		<td>
			<% = apintLogonEigyoshoCd %>
		</td>
	</tr>
	</table>
</div>
<%
End If
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:850px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
	    <td class="cell_header cell_center" colspan="4">出力単位設定</td>
	</tr>
	<tr>
	    <td class="cell_header" style="width: 120px;">
			出力単位
		</td>
		<td class="cell_field" colspan="3">
			<label for="intOutputTanni_<%=P_CON_OUTPUT_TANNI_KIGYO%>">
				<input type="radio" name="intOutputTanni"
				 id="intOutputTanni_<%=P_CON_OUTPUT_TANNI_KIGYO%>"
				 value="<%=P_CON_OUTPUT_TANNI_KIGYO%>"
				 <% = cfCompareToChecked(apintOutputTanni, P_CON_OUTPUT_TANNI_KIGYO) %>
				 />企業別受注状況
			</label>
			<label for="intOutputTanni_<%=P_CON_OUTPUT_TANNI_TENPO%>">
				<input type="radio" name="intOutputTanni"
				 id="intOutputTanni_<%=P_CON_OUTPUT_TANNI_TENPO%>"
				 value="<%=P_CON_OUTPUT_TANNI_TENPO%>"
				 <% = cfCompareToChecked(apintOutputTanni, P_CON_OUTPUT_TANNI_TENPO) %>
				 />店舗別受注状況
			</label>
			<label for="intOutputTanni_<%=P_CON_OUTPUT_TANNI_MEISAI%>">
				<input type="radio" name="intOutputTanni"
				 id="intOutputTanni_<%=P_CON_OUTPUT_TANNI_MEISAI%>"
				 value="<%=P_CON_OUTPUT_TANNI_MEISAI%>"
				 <% = cfCompareToChecked(apintOutputTanni, P_CON_OUTPUT_TANNI_MEISAI) %>
				 />受注明細
			</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_header cell_center" colspan="4">検索条件</td>
	</tr>
	<% If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg Then %>
	<tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
			営業所名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idEigyoshoSelector" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="idEigyoshoSelector_9999AllAnd0None"  value="1">
			<% If apEigyoshoResultFlg Then %>
				<input type="hidden" aspitignore="true" id="idEigyoshoSelector_InitValue"  value="9999">
			<% Else %>
				<input type="hidden" aspitignore="true" id="idEigyoshoSelector_InitValue"  value="<% = Session("wk_BrcCD") %>">
			<% End If %>
		</td>
	</tr>
	<%End If %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki">
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="strKigyoCd" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="strKigyoCd" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" aspitignore="true" id="strKigyoCd_InitValue"     value="<% = apstrKigyoCd %>">
			<input type="hidden" aspitignore="true" id="strKigyoCd_FlagNoSelect"  value="1">
	        <% If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg Then %>
			    <input type="hidden" aspitignore="true" id="strKigyoCd_IdEigyoshoSelect"  value="idEigyoshoSelector">
	        <%End If %>
		    <input type="hidden" aspitignore="true" id="strKigyoCd_ExcludeUnavailable" value="1">
	</td>
	</tr>
	<tr>
	    <td class="cell_header">
			配送パターン
		</td>
		<td class="cell_field" style="padding: 3px; width:280px; border-right:none;">
		    <select id="strHaisouPatternCd" name="strHaisouPatternCd" class="sel_100per" size="5" multiple>
		    </select>
		    <input type="hidden" id="strHaisouPatternCd_InitValue"     value="<% = 0 %>">
		    <input type="hidden" id="strHaisouPatternCd_FlagNoSelect"  value="2" >
		    <input type="hidden" id="strHaisouPatternCd_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>" >
		    <input type="hidden" id="strHaisouPatternCd_CouplingType"     value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>" >
		    <input type="hidden" id="strHaisouPatternCd_IdKigyoSelect" value="strKigyoCd" >
		    <input type="hidden" id="strHaisouPatternCd_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
		    <input type="hidden" id="strHaisouPatternCd_ReferHacchuControl"  value="1" /> 
		</td>
		<td class="cell_field" style="border-left:none; white-space:nowrap;" colspan="2">
		    <label for="intKaiPageHaisouPattern_0">
				<input type="radio" name="intKaiPageHaisouPattern"
				 id="intKaiPageHaisouPattern_0"
				 value="0"
				 <% = cfCompareToChecked(apintKaiPageHaisouPattern, 0) %>
				 />配送パターンごとに改ページしない
			</label>
			<br />
			<label for="intKaiPageHaisouPattern_1">
				<input type="radio" name="intKaiPageHaisouPattern"
				 id="intKaiPageHaisouPattern_1"
				 value="1"
				 <% = cfCompareToChecked(apintKaiPageHaisouPattern, 1) %>
				 />配送パターンごとに改ページする
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<%=apstrNouhinbiLbl %>
		</td>
		<td class="cell_field" colspan="3">
		    <% '管理者の場合はテキストボックス%>
		    <% If apstrComType = CON_ASPIT Then %>
			    <input type="text" id="dateNouhinbiFrom_Y" aspitdate="true" class="txtNum4" value="<%=cfYear(apdateNouhinbiFrom)%>" maxlength="4">年
		    <% Else %>
			<select id="dateNouhinbiFrom_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinbiFrom), NULL) %>
			</select>年
			<%End If %>
			<select id="dateNouhinbiFrom_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinbiFrom), NULL) %>
			</select>月
			<select id="dateNouhinbiFrom_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinbiFrom), NULL) %>
			</select>日
			<span id="dateNouhinbiFrom_W">　</span>
			<img name="imgNouhinbiFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　～　
			<% '管理者の場合はテキストボックス%>
		    <% If apstrComType = CON_ASPIT Then %>
		        <input type="text"  id="dateNouhinbiTo_Y" aspitdate="true"  class="txtNum4" maxlength="4"  value="<%=cfYear(apdateNouhinbiTo) %>">年
		    <%Else %>
			<select id="dateNouhinbiTo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinbiTo), NULL) %>
			</select>年
			<%End If %>
			<select id="dateNouhinbiTo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinbiTo), NULL) %>
			</select>月
			<select id="dateNouhinbiTo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinbiTo), NULL) %>
			</select>日
			<span id="dateNouhinbiTo_W">　</span>
			<img name="imgNouhinbiTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
	<tr>
	    <td class="cell_header">
			仕分グループ
		</td>
		<td class="cell_field" colspan="3">
			<select id="strShiwakeGroupCd" name="strShiwakeGroupCd" style = "width:280px;" >
		    </select>
			<input type="hidden" aspitignore="true" id="strShiwakeGroupCd_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="strShiwakeGroupCd_FlagNoSelect"  value="2">
	        <% If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg Then %>
			    <input type="hidden" aspitignore="true" id="strShiwakeGroupCd_IdEigyoshoSelect"  value="idEigyoshoSelector">
	        <%End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材コード
		</td>
		<td class="cell_field" colspan="3" style="padding: 3px;">
			<div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="13"
				 value="<% = apstrShokuzaiCodeFrom %>" />
			</div>
			<div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strShokuzaiCode" class="txtCode"><% = apstrShokuzaiCode %></textarea>
				<input type="hidden" id="strShokuzaiCodeTemp" />
			</div>
			<div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="13"
				 value="<% = apstrShokuzaiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材名
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="strShokuzaiName" class="txtName" maxlength="30"
			 value="<% = apstrShokuzaiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			受注確定状況
		</td>
		<td class="cell_field" colspan="3">
			<label for="intJuchuKakuteiKubun_<%=P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI%>">
				<input type="radio" name="intJuchuKakuteiKubun"
				 id="intJuchuKakuteiKubun_<%=P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI%>"
				 value="<%=P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI%>"
				 <% = cfCompareToChecked(apintJuchuKakuteiKubun, P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI) %>
				 />発注締前の未確定分のみ
			</label>
			<label for="intJuchuKakuteiKubun_<%=P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI%>">
				<input type="radio" name="intJuchuKakuteiKubun"
				 id="intJuchuKakuteiKubun_<%=P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI%>"
				 value="<%=P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI%>"
				 <% = cfCompareToChecked(apintJuchuKakuteiKubun, P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI) %>
				 />受注確定分および発注締前の未確定分
			</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_header cell_center" colspan="4">集計・出力設定</td>
	</tr>
	<tr>
		<td class="cell_header">
			集計単位
		</td>
		<td class="cell_field" colspan="3">
			<label for="intShukeiTanni_<%=P_CON_SHUKEI_TANNI_KIKAN%>">
				<input type="radio" name="intShukeiTanni"
				 id="intShukeiTanni_<%=P_CON_SHUKEI_TANNI_KIKAN%>"
				 value="<%=P_CON_SHUKEI_TANNI_KIKAN%>"
				 <% = cfCompareToChecked(apintShukeiTanni, P_CON_SHUKEI_TANNI_KIKAN) %>
				 />期間集計
			</label>
			<label for="intShukeiTanni_<%=P_CON_SHUKEI_TANNI_NOUHINBI%>">
				<input type="radio" name="intShukeiTanni"
				 id="intShukeiTanni_<%=P_CON_SHUKEI_TANNI_NOUHINBI%>"
				 value="<%=P_CON_SHUKEI_TANNI_NOUHINBI%>"
				 <% = cfCompareToChecked(apintShukeiTanni, P_CON_SHUKEI_TANNI_NOUHINBI) %>
				 /><%=apstrNouhinbiLbl %>単位
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			出力方法
		</td>
		<td id ="td_OutputMethodRadio" class="cell_field" style="padding:3px; width: 280px;">
		    <table>
		    <tr><td>
			    <label for="intOutputMethod_<%=P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO%>">
				    <input type="radio" name="intOutputMethod"
				     id="intOutputMethod_<%=P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO%>"
				     value="<%=P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO%>"
				     <% = cfCompareToChecked(apintOutputMethod, P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO) %>
				     />食材別に納品先店舗毎の受注数量を出力
			    </label>
			</td></tr>
			<tr><td>
			    <label for="intOutputMethod_<%=P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI%>">
				    <input type="radio" name="intOutputMethod"
				     id="intOutputMethod_<%=P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI%>"
				     value="<%=P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI%>"
				     <% = cfCompareToChecked(apintOutputMethod, P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI) %>
				     />納品先店舗別に食材毎の受注数量を出力
			    </label>
			</td></tr>
			<tr><td>
			    <label for="intOutputMethod_<%=P_CON_OUTPUT_METHOD_EACH_SHOKUZAI%>">
				    <input type="radio" name="intOutputMethod"
				     id="intOutputMethod_<%=P_CON_OUTPUT_METHOD_EACH_SHOKUZAI%>"
				     value="<%=P_CON_OUTPUT_METHOD_EACH_SHOKUZAI%>"
				     <% = cfCompareToChecked(apintOutputMethod, P_CON_OUTPUT_METHOD_EACH_SHOKUZAI) %>
				     />納品先に関わらず食材毎の受注数量を出力
			    </label>
			</td></tr>
			</table>
		</td>
		<td class="cell_header cell_OutputOrder" style="width: 100px;">
			出力順
		</td>
		<td class="cell_field cell_OutputOrder" class="nodisp">
		    <div id="OutputMethod_ShokuzaiTenpo">
		        <label for="intOutputOrder_<%=P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO%>" >
				    <input type="radio" name="intOutputOrder" 
				     id="intOutputOrder_<%=P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO%>"
				     value="<%=P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO%>"
				     <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO) %>
				     /><%=apstrNouhinbiLbl %>、食材、店舗
			    </label>
			    <br />
			    <label for="intOutputOrder_<%=P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI%>" >
				    <input type="radio" name="intOutputOrder" 
				     id="intOutputOrder_<%=P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI%>"
				     value="<%=P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI%>"
				     <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI) %>
				     />食材、店舗、<%=apstrNouhinbiLbl %>
			    </label>
			</div>
			<div id ="OutputMethod_TenpoShokuzai" class="nodisp">
			    <label for="intOutputOrder_<%=P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI%>" >
				    <input type="radio" name="intOutputOrder" 
				     id="intOutputOrder_<%=P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI%>"
				     value="<%=P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI%>"
				     <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI) %>
				     /><%=apstrNouhinbiLbl %>、店舗、食材
			    </label>
			    <br />
			    <label for="intOutputOrder_<%=P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI%>" >
				    <input type="radio" name="intOutputOrder" 
				     id="intOutputOrder_<%=P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI%>"
				     value="<%=P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI%>"
				     <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI) %>
				     />店舗、<%=apstrNouhinbiLbl %>、食材
			    </label>
			    <br />
			    <label for="intOutputOrder_<%=P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI%>" >
				    <input type="radio" name="intOutputOrder" 
				     id="intOutputOrder_<%=P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI%>"
				     value="<%=P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI%>"
				     <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI) %>
				     />店舗、食材、<%=apstrNouhinbiLbl %>
			    </label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材表示単位
		</td>
		<td class="cell_field" colspan="3">
			<label for="intDisplayTanni_<%=P_CON_DISPLAY_TANNI_TANKA%>">
				<input type="radio" name="intDisplayTanni"
				 id="intDisplayTanni_<%=P_CON_DISPLAY_TANNI_TANKA%>"
				 value="<%=P_CON_DISPLAY_TANNI_TANKA%>"
				 <% = cfCompareToChecked(apintDisplayTanni, P_CON_DISPLAY_TANNI_TANKA) %>
				 />単価単位
			</label>
			<label for="intDisplayTanni_<%=P_CON_DISPLAY_TANNI_HACCHU%>">
				<input type="radio" name="intDisplayTanni"
				 id="intDisplayTanni_<%=P_CON_DISPLAY_TANNI_HACCHU%>"
				 value="<%=P_CON_DISPLAY_TANNI_HACCHU%>"
				 <% = cfCompareToChecked(apintDisplayTanni, P_CON_DISPLAY_TANNI_HACCHU) %>
				 />発注単位
			</label>
		</td>
	</tr>
	
	
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	
	<%'営業所セレクトボックス表示用hidden項目%>
    <input type="hidden" id="blnEigyoshoResultFlg"      value="<%= cfIIf(apEigyoshoResultFlg, 1, 0) %>" />
	<input type="hidden" id="blnExistTohoOrderingGroupUseFlg"  value="<%= cfIIf(apExistTohoOrderingGroupUseFlg, 1, 0) %>">

	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
    <input type="hidden" id="idSelect_Common_EigyoshoSelectCd"	name="Select_Common_EigyoshoSelectCd"	value="<%= apintEigyoshoSelectCd %>">
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"				value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
	
	<%'納品日のラベル' %>
	<input type="hidden" id="hidNouhinbiLbl" value="<%=apstrNouhinbiLbl %>">
</div>
</form>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 帳票出力用
'--------------------------------------------------
%>
<div id="divReport" class="nodisp">
</div>

<%
'--------------------------------------------------
' ダウンロード用
'--------------------------------------------------
%>
<div id="divDownload" class="nodisp">
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'営業所検索レイヤー用
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(False)
%>

<%
End Sub
%>
