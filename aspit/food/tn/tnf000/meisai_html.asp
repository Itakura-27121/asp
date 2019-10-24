<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 表示順に「企業食材コード」を追加 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 表示順に「食材コード指定順」を追加 by 藤本
'*              : Rev 17.1.6    No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame">
	<table class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px" style="width:120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="2">納品先選択</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN" style="width:120px">
			<span class="LayerTitle">企業</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngKigyo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="lngKigyo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				</td>
				<td>
					<select id="lngKigyo" style="display:inline;width:100%">
					</select>
					<input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="<% = aplngKigyo %>">
					<input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
					<input type="hidden" aspitignore="true" id="lngKigyo_RequireEigyosho" value="1">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuTenpoSearchAreaOpener_TN">
			<span class="LayerTitle">店舗</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="intTenpo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="intTenpo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				</td>
				<td>
					<select id="intTenpo" style="display:inline;width:100%">
					</select>
					<input type="hidden" aspitignore="true" id="intTenpo_InitValue"       value="<% = apintTenpo %>">
					<input type="hidden" aspitignore="true" id="intTenpo_RequireEigyosho" value="1">
					<input type="hidden" aspitignore="true" id="intTenpo_IdKigyoSelect"   value="lngKigyo">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search" id="tdHeadHacchuMotoDenpyoNo">
			発注元伝票番号
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		</td>
		<td class="cell_field" colspan="3">
			<input type="text" id="strHacchuMotoDenpyoNo" class="txtAlphabet" maxlength="18" style="width: 150px;"
			 value="<% = apstrHacchuMotoDenpyoNo %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">納品日</td>
		<td class="cell_field">
			<label for="intNouhinbiKubun_<%=P_CON_NOUHINBI_KUBUN_SHITEIBI%>">
				<input type="radio" name="intNouhinbiKubun"
				 id="intNouhinbiKubun_<%=P_CON_NOUHINBI_KUBUN_SHITEIBI%>"
				 value="<%=P_CON_NOUHINBI_KUBUN_SHITEIBI%>"
				 <% = cfCompareToChecked(apintNouhinbiKubun, P_CON_NOUHINBI_KUBUN_SHITEIBI) %>
				 />指定日
			</label>
			<label for="intNouhinbiKubun_<%=P_CON_NOUHINBI_KUBUN_CHOKKIN%>">
				<input type="radio" name="intNouhinbiKubun"
				 id="intNouhinbiKubun_<%=P_CON_NOUHINBI_KUBUN_CHOKKIN%>"
				 value="<%=P_CON_NOUHINBI_KUBUN_CHOKKIN%>"
				 <% = cfCompareToChecked(apintNouhinbiKubun, P_CON_NOUHINBI_KUBUN_CHOKKIN) %>
				 />直近納品可能日
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<select id="dateNouhinbi_Y" aspitdate="true">
				<% Call csMakeNumberList(Year(Now), P_CON_MAX_YEAR, 4, cfYear(apdateNouhinbi), Null) %>
			</select>年
			<select id="dateNouhinbi_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinbi), Null) %>
			</select>月
			<select id="dateNouhinbi_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinbi), Null) %>
			</select>日
			<span id="dateNouhinbi_W">　</span>
			<img id="imgNouhinbi_Calender" name="imgNouhinbi_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button nodisp" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgNouhinbi_Calender_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="imgCalender" alt="" title="" />
		</td>
	</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<colgroup>
		<col width="120px" style="width:120px">
		<col width="300px" style="width:300px">
		<col width="100px" style="width:100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">食材絞込条件</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先コード
		</td>
		<td class="cell_field" colspan="3" style="padding: 3px;">
			<div id="idShiiresakiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strShiiresakiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeFrom %>" />
			</div>
			<div id="idShiiresakiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strShiiresakiCode" class="txtCode"><% = apstrShiiresakiCode %></textarea>
				<input type="hidden" aspitignore="true" id="strShiiresakiCodeTemp" />
			</div>
			<div id="idShiiresakiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strShiiresakiCodeTo" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先名称
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="strShiiresakiName" class="txtName" maxlength="30"
			 value="<% = apstrShiiresakiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">大分類</td>
		<td class="cell_field" colspan="3">
			<select id="intDaiBunrui" name="intDaiBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intDaiBunrui_InitValue" value="<% = apintDaiBunrui %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">中分類</td>
		<td class="cell_field">
			<select id="intChuBunrui" name="intChuBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intChuBunrui_InitValue"   value="<% = apintChuBunrui %>">
			<input type="hidden" aspitignore="true" id="intChuBunrui_IdDaiBunrui" value="intDaiBunrui">
		</td>
		<td class="cell_header">小分類</td>
		<td class="cell_field">
			<select id="intShoBunrui" name="intShoBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intShoBunrui_InitValue"   value="<% = apintShoBunrui %>">
			<input type="hidden" aspitignore="true" id="intShoBunrui_IdDaiBunrui" value="intDaiBunrui">
			<input type="hidden" aspitignore="true" id="intShoBunrui_IdChuBunrui" value="intChuBunrui">
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">食材コード</td>
		<td class="cell_field" colspan="3">
			<label for="intShokuzaiCodeKubun_<%=P_CON_SHOKUZAI_CODE_KUBUN_JISHA%>">
				<input type="radio" name="intShokuzaiCodeKubun"
				 id="intShokuzaiCodeKubun_<%=P_CON_SHOKUZAI_CODE_KUBUN_JISHA%>"
				 value="<%=P_CON_SHOKUZAI_CODE_KUBUN_JISHA%>"
				 <% = cfCompareToChecked(apintShokuzaiCodeKubun, P_CON_SHOKUZAI_CODE_KUBUN_JISHA) %>
				 />自社コード
			</label>
			<label for="intShokuzaiCodeKubun_<%=P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI%>">
				<input type="radio" name="intShokuzaiCodeKubun"
				 id="intShokuzaiCodeKubun_<%=P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI%>"
				 value="<%=P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI%>"
				 <% = cfCompareToChecked(apintShokuzaiCodeKubun, P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI) %>
				 />企業食材コード
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" style="padding: 3px;">
			<div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShokuzaiCodeFrom %>" />
			</div>
			<div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strShokuzaiCode" class="txtCode"><% = apstrShokuzaiCode %></textarea>
				<input type="hidden" aspitignore="true" id="strShokuzaiCodeTemp" />
			</div>
			<div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="20"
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
			キーワード
			<br>
			<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" name="imgAddRow" class="img_button left" style="margin: 10px 10px 0px 0px;"
			 alt="行追加" title="行追加" />
		 </td>
		<td class="cell_field" colspan="3">
			<ul id="idKeyword">
				<li>＊ <input type="text" id="strKeyword_0" class="txtKeyword" maxlength="50" value="<% = apstrKeyword(0) %>" /> ＊</li>
				<li>＊ <input type="text" id="strKeyword_1" class="txtKeyword" maxlength="50" value="<% = apstrKeyword(1) %>" /> ＊</li>
				<li>＊ <input type="text" id="strKeyword_2" class="txtKeyword" maxlength="50" value="<% = apstrKeyword(2) %>" /> ＊</li>
			</ul>
			<input type="hidden" id="intKeywordCount" value="<%= apintKeywordCount %>">
			<ul id="idKeywordBase" class="nodisp">
				<li class="addedKeyword">＊ <input type="text" class="txtKeyword" maxlength="50" value="" /> ＊</li>
			</ul>
		</td>
	</tr>
	<tr>
		<td class="cell_header">オーダーブック</td>
		<td class="cell_field">
			<label for="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_INCLUDE%>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_INCLUDE%>"
				 value="<%=P_CON_ORDERBOOK_KUBUN_INCLUDE%>"
				 <% = cfCompareToChecked(apintOrderbookKubun, P_CON_ORDERBOOK_KUBUN_INCLUDE) %>
				 />含む
			</label>
			<label for="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_EXCLUDE%>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_EXCLUDE%>"
				 value="<%=P_CON_ORDERBOOK_KUBUN_EXCLUDE%>"
				 <% = cfCompareToChecked(apintOrderbookKubun, P_CON_ORDERBOOK_KUBUN_EXCLUDE) %>
				 />含まない
			</label>
			<label for="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_ALL%>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%=P_CON_ORDERBOOK_KUBUN_ALL%>"
				 value="<%=P_CON_ORDERBOOK_KUBUN_ALL%>"
				 <% = cfCompareToChecked(apintOrderbookKubun, P_CON_ORDERBOOK_KUBUN_ALL) %>
				 />全て
			</label>
		</td>
		<td class="cell_header">取扱終了食材</td>
		<td class="cell_field">
			<label for="blnIncludeDiscon">
				<input type="checkbox" id="blnIncludeDiscon" value="1" <% = cfIIf(apblnIncludeDiscon, "checked", "") %> />含む
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">入力実績</td>
		<td class="cell_field" colspan="3">
			過去
			<select id="intUseMonth">
				<option value="0" <% = cfCompareToSelected(apintUseMonth, 0) %>></option>
				<option value="1" <% = cfCompareToSelected(apintUseMonth, 1) %>>1</option>
				<option value="2" <% = cfCompareToSelected(apintUseMonth, 2) %>>2</option>
				<option value="3" <% = cfCompareToSelected(apintUseMonth, 3) %>>3</option>
			</select>
			ヶ月以内に発注入力を行った食材
		</td>
	</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="2">明細表示条件</td>
	</tr>
	<tr>
		<td class="cell_header">表示件数</td>
		<td class="cell_field">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<tr>
		<td class="cell_header">表示順</td>
		<td class="cell_field" style="line-height:20px;padding-bottom:3px;">
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE%>"
				 value="<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_SHOKUZAI_CODE) %>
				 />食材コード
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHIIRESAKI%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHIIRESAKI%>"
				 value="<%=P_CON_DISPLAY_ORDER_SHIIRESAKI%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_SHIIRESAKI) %>
				 />仕入先
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_NAME%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_NAME%>"
				 value="<%=P_CON_DISPLAY_ORDER_SHOKUZAI_NAME%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_SHOKUZAI_NAME) %>
				 />食材名
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE%>"
				 value="<%=P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE) %>
				 />企業食材コード
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI%>"
				 value="<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI) %>
				 />食材コード指定順
			</label>
			<br/>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>"
				 value="<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT) %>
				 />オーダーブック出力順
			</label>
			（基準日：
			<select id="dateObKijunbi_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateObKijunbi), NULL) %>
			</select>年
			<select id="dateObKijunbi_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateObKijunbi), NULL) %>
			</select>月
			<select id="dateObKijunbi_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateObKijunbi), NULL) %>
			</select>日
			<span id="dateObKijunbi_W">　</span>
			<img id="imgObKijunbi_Calender" name="imgObKijunbi_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button nodisp" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgObKijunbi_Calender_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="imgCalender" alt="" title="" />
			）
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"				value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
</div>
</form>


<%'画面遷移用フォーム%>
<form name="frmMoveDownload" action="../tnf040/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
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
<div id="idInsertRecordLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">食材コード無し行追加</div>
		</div>
	</div>
	
	<div id="idInsertRecordLayerMeisai" style="margin-top: 10px;">
	<form id="frmInsertRecord" name="frmInsertRecord">
		<table>
		<colgroup>
			<col width="50px">
			<col width="10px">
			<col width="*">
		</colgroup>
		<tr>
			<td>納品先</td>
			<td>:</td>
			<td id="tdNouhinsaki" nowrap></td>
		</tr>
		</table>
		<div id="idMessageBlock_InsertRecord" class="nodisp">
			<div id="spanMessage_InsertRecord" class="forMessage" style="text-align:center;"></div>
		</div>
		<div id="divInsertRecord">
			<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
			<colgroup>
				<col width="120px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
					<span class="LayerTitle">発注先仕入先</span>
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
					<input type="hidden" class="Id_TextField" value="strHacchuSakiShiiresakiText_InsertRecord" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="" />
				</td>
				<td class="cell_field" nowrap>
					<table width="100%">
					<tr>
						<td width="125px">
							<input type="text" id="strHacchuSakiShiiresakiText_InsertRecord" maxlength="20" class="txtAlphabet" style="width: 120px;"
							 value="" />
							<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_IdLabel"   value="strHacchuSakiShiiresakiText_InsertRecord_Label">
							<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_IdSelect"  value="strHacchuSakiShiiresakiText_InsertRecord_Select">
							<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_InitValue" value="0">
						</td>
						<td>
							<span id="strHacchuSakiShiiresakiText_InsertRecord_Label"></span>
							<select id="strHacchuSakiShiiresakiText_InsertRecord_Select" style="display:none;width:100%" onChange="asChangeHacchuSakiShiiresaki_InsertRecord();" >
								<option value=""></option>
							</select>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
			
			<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
			<tbody id="tbodyMeisai_InsertRecord">
			<tr>
				<td class="cell_header cell_center" style="width:115px">企業食材コード</td>
				<td class="cell_header cell_center" style="width:385px">食材名</td>
				<td class="cell_header cell_center" style="width:150px">規格</td>
				<td class="cell_header cell_center" style="width:40px">入数</td>
			</tr>
			<tr>
				<td class="cell_field cell_center">
					<input type="text" id="strKigyoCode_InsertRecord_0" class="txt_100per" maxlength="13" value="" />
				</td>
				<td class="cell_field cell_center">
					<input type="text" id="strShokuzaiName_InsertRecord_0" class="txt_100per" maxlength="50" value="" />
				</td>
				<td class="cell_field cell_center">
					<input type="text" id="strKikaku_InsertRecord_0" class="txt_100per" maxlength="20" value="" />
				</td>
				<td class="cell_field cell_center">
					<input type="text" id="curIrisu_InsertRecord_0" class="txtNum5" maxlength="4" value="" />
				</td>
			</tr>
			</tbody>
			</table>
			<input type="hidden" id="intRecordCount_InsertRecord" value="<%= 1 %>">

			<div style="width: 100%">
				<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" name="imgAddRow_InsertRecord" class="img_button left" style="margin: 10px 10px 0px 0px;"
				 alt="行追加" title="行追加" />
			</div>
			<div style="width: 100%">
				<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgTempSave_InsertRecord" class="img_button right" style="margin: 10px 10px 0px 0px;"
				 alt="一時保存" title="一時保存" />
			</div>
			<table class="nodisp">
			<tbody id="tbodyBase_InsertRecord">
				<tr>
					<td class="cell_field cell_center">
						<input type="text" class="strKigyoCode_InsertRecord txt_100per" maxlength="13" value="" />
					</td>
					<td class="cell_field cell_center">
						<input type="text" class="strShokuzaiName_InsertRecord txt_100per" maxlength="50" value="" />
					</td>
					<td class="cell_field cell_center">
						<input type="text" class="strKikaku_InsertRecord txt_100per" maxlength="20" value="" />
					</td>
					<td class="cell_field cell_center">
						<input type="text" class="curIrisu_InsertRecord txtNum5" maxlength="4" value="" />
					</td>
				</tr>
			</tbody>
			</table>
		</div>
	</form>
	</div>
</div>
<div id="idInputBikouLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">発注書備考入力</div>
		</div>
	</div>
	<div id="idInputBikouLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idDisplayAmountOrderedLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">発注済数量表示</div>
		</div>
	</div>
	<div id="idDisplayAmountOrderedLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idHacchuMotoDenpyoNoListLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">発注元伝票番号一覧</div>
		</div>
	</div>
	<div id="idHacchuMotoDenpyoNoListLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idChangeDenpyoLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">発注元伝票番号・納品日変更</div>
		</div>
	</div>
	<div id="idChangeDenpyoLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'仕入先発注企業検索レイヤー用
Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
'仕入先発注店舗検索レイヤー用
Call csCreateShiiresakiHacchuTenpoSearchLayerHtml_TN(False)
'発注先仕入先検索レイヤー用
Call csCreateHacchuSakiShiiresakiSearchLayerHtml_TN(True)
%>

<%
End Sub
%>
