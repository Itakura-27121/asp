<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'*              : Rev17.1.6   No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' ログイン情報表示部（デバッグモード時のみ表示）
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
【tnf060】▼情報表示部DIV▼（デバッグモード時のみ表示）<br>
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
<div id="divKensaku" class="divKensakuFrame nodisp" style="height:auto; width:900px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px" style="width:120px">
		<col width="330px" style="width:330px">
		<col width="120px" style="width:120px">
		<col width="330px" style="width:330px">
	</colgroup>
	<tr>
	    <td class="cell_header cell_center" colspan="4">発注伝票絞り込み条件</td>
	</tr>
	<tr>
	    <td class="cell_header_search HacchuMotoShiiresakiSearchAreaOpener_TN">
			<span class="LayerTitle">中帳合</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngHacchuMotoShiiresaki" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<table width="100%">
			<tr>
				<td width="185px">
					<input type="text" id="lngHacchuMotoShiiresaki_Text" maxlength="20" class="txtAlphabet" style="width: 180px;" />
				</td>
				<td>
					<select id="lngHacchuMotoShiiresaki" style="display:inline;width:550px">
					</select>
					<input type="hidden" aspitignore="true" id="lngHacchuMotoShiiresaki_InitValue"    value="<% = aplngHacchumotoShiiresakiCd %>">
					<input type="hidden" aspitignore="true" id="lngHacchuMotoShiiresaki_FlagNoMiddle" value="<% = 1 %>">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN">
			<span class="LayerTitle">企業</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuKigyo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<table width="100%">
			<tr>
				<td width="185px">
					<input type="text" id="lngShiiresakiHacchuKigyo_Text" maxlength="20" class="txtAlphabet" style="width: 180px;" />
				</td>
				<td>
					<select id="lngShiiresakiHacchuKigyo" style="display:inline;width:550px">
					</select>
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_InitValue"       value="<% = aplngKigyoCd %>">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_FlagNoSelect"    value="1" />
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_RequireEigyosho" value="1">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_IdShiiresaki"    value="lngHacchuMotoShiiresaki">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuTenpoSearchAreaOpener_TN">
			<span class="LayerTitle">店舗</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuTenpo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<table width="100%">
			<tr>
				<td width="185px">
					<input type="text" id="lngShiiresakiHacchuTenpo_Text" maxlength="20" class="txtAlphabet" style="width: 180px;" />
				</td>
				<td>
					<select id="lngShiiresakiHacchuTenpo" style="display:inline;width:550px">
					</select>
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_InitValue"       value="<% = aplngTenpoCd %>">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_RequireEigyosho" value="1">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_IdShiiresaki"    value="lngHacchuMotoShiiresaki">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_IdKigyoSelect"   value="lngShiiresakiHacchuKigyo">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
	    <td class="cell_header" rowspan="3">
			<span id="ShiteiDateLbl">発注日</span>
		</td>
		<td class="cell_field" colspan="3">
		    <label for="intShiteiDateKubun_<%=P_CON_SHITEI_DATE_HACCHU%>">
				<input type="radio" name="intShiteiDateKubun"
				 id="intShiteiDateKubun_<%=P_CON_SHITEI_DATE_HACCHU%>"
				 value="<%=P_CON_SHITEI_DATE_HACCHU%>"
				 <% = cfCompareToChecked(apintShiteiDateKubun, P_CON_SHITEI_DATE_HACCHU) %>
				 />発注日
			</label>
			<label for="intShiteiDateKubun_<%=P_CON_SHITEI_DATE_NOUHIN%>">
				<input type="radio" name="intShiteiDateKubun"
				 id="intShiteiDateKubun_<%=P_CON_SHITEI_DATE_NOUHIN%>"
				 value="<%=P_CON_SHITEI_DATE_NOUHIN%>"
				 <% = cfCompareToChecked(apintShiteiDateKubun, P_CON_SHITEI_DATE_NOUHIN) %>
				 />納品日
			</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field" colspan="3">
	        <label for="intDateRangeKubun_<%=P_CON_DATE_RANGE_KUBUN_A_DAY%>">
				<input type="radio" name="intDateRangeKubun"
				 id="intDateRangeKubun_<%=P_CON_DATE_RANGE_KUBUN_A_DAY%>"
				 value="<%=P_CON_DATE_RANGE_KUBUN_A_DAY%>"
				 <% = cfCompareToChecked(apintDateRangeKubun, P_CON_DATE_RANGE_KUBUN_A_DAY) %>
				 />単日指定
			</label>
			<label for="intDateRangeKubun_<%=P_CON_DATE_RANGE_KUBUN_RANGE%>">
				<input type="radio" name="intDateRangeKubun"
				 id="intDateRangeKubun_<%=P_CON_DATE_RANGE_KUBUN_RANGE%>"
				 value="<%=P_CON_DATE_RANGE_KUBUN_RANGE%>"
				 <% = cfCompareToChecked(apintDateRangeKubun, P_CON_DATE_RANGE_KUBUN_RANGE) %>
				 />範囲指定
			</label>
	    </td>
	</tr>	
	<tr>
	    <td class="cell_field" colspan="3">
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="dateShiteiDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=cfYear(apdateShiteiDateFrom) %>">年
	    <% Else %>
			<select id="dateShiteiDateFrom_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiteiDateFrom), null) %>
			</select>年
		<% End If %>
			<select id="dateShiteiDateFrom_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiteiDateFrom), null) %>
			</select>月
			<select id="dateShiteiDateFrom_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateShiteiDateFrom), null) %>
			</select>日
			<span id="dateShiteiDateFrom_W">　</span>
			<img name="imgShiteiDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　～　
		<% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="dateShiteiDateTo_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=cfYear(apdateShiteiDateTo) %>">年
	    <% Else %>
			<select id="dateShiteiDateTo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiteiDateTo), null) %>
			</select>年
		<% End If %>
			<select id="dateShiteiDateTo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiteiDateTo), null) %>
			</select>月
			<select id="dateShiteiDateTo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateShiteiDateTo), null) %>
			</select>日
			<span id="dateShiteiDateTo_W">　</span>
			<img name="imgShiteiDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" id="imgCalendarOn" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			<img src="<%=G_CON_IMG_CALENDER_DIS %>" id="imgCalendarOff" class="imgCalender nodisp" />
	    </td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先コード
		</td>
		<td class="cell_field" colspan="3" >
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
					<input type="radio" name="intShiiresakiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intShiiresakiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intShiiresakiCodeShiteiMethod" class="rdoShiteiMethod"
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
			仕入先名
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="strShiiresakiName" class="txtName" maxlength="50"
			 value="<% = apstrShiiresakiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2" >
			伝票番号
		</td>
		<td class="cell_field" colspan="3">
			<label for="intDenpyoNumberKubun_<%=P_CON_DENPYO_NUMBER_KUBUN_JISHA%>">
				<input type="radio" name="intDenpyoNumberKubun"
				 id="intDenpyoNumberKubun_<%=P_CON_DENPYO_NUMBER_KUBUN_JISHA%>"
				 value="<%=P_CON_DENPYO_NUMBER_KUBUN_JISHA%>"
				 <% = cfCompareToChecked(apintDenpyoNumberKubun, P_CON_DENPYO_NUMBER_KUBUN_JISHA) %>
				 />自社伝票番号
			</label>
			<label for="intDenpyoNumberKubun_<%=P_CON_DENPYO_NUMBER_KUBUN_HACCHUMOTO%>">
				<input type="radio" name="intDenpyoNumberKubun"
				 id="intDenpyoNumberKubun_<%=P_CON_DENPYO_NUMBER_KUBUN_HACCHUMOTO%>"
				 value="<%=P_CON_DENPYO_NUMBER_KUBUN_HACCHUMOTO%>"
				 <% = cfCompareToChecked(apintDenpyoNumberKubun, P_CON_DENPYO_NUMBER_KUBUN_HACCHUMOTO) %>
				 />発注元伝票番号
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3">
			<div id="idDenpyoNumberText" class="left wrapTxtCodeFrom">
				<input type="text" id="strDenpyoNumberFrom" class="txtAlphabet txtCode" maxlength="18"
				 value="<% = apstrDenpyoNumberFrom %>" />
			</div>
			<div id="idDenpyoNumberTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strDenpyoNumber" class="txtCode"><% = apstrDenpyoNumber %></textarea>
				<input type="hidden" id="strDenpyoNumberTemp" />
			</div>
			<div id="idDenpyoNumberTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strDenpyoNumberTo" class="txtAlphabet txtCode" maxlength="18"
				 value="<% = apstrDenpyoNumberTo %>" disabled />
			</div>
			<div class="left">
				<label for="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intDenpyoNumberShiteiMethod" class="rdoShiteiMethod"
					 id="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintDenpyoNumberMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intDenpyoNumberShiteiMethod" class="rdoShiteiMethod"
					 id="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintDenpyoNumberMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intDenpyoNumberShiteiMethod" class="rdoShiteiMethod"
					 id="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintDenpyoNumberMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intDenpyoNumberShiteiMethod" class="rdoShiteiMethod"
					 id="intDenpyoNumberShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintDenpyoNumberMethod, G_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
	    <td class="cell_header">発注書送信</td>
		<td class="cell_field">
		    <input type="radio" value="<%=P_CON_SOUSHIN_KUBUN_ALL %>" name="intHacchuSoushinKubun" 
		     id="intHacchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_ALL %>" 
		     <% = cfCompareToChecked(apintHacchuSoushinKubun, P_CON_SOUSHIN_KUBUN_ALL) %>
		     />
		    <label for="intHacchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_ALL %>">全て</label>
		    <input type="radio" value="<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>" name="intHacchuSoushinKubun" 
		     id="intHacchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>" 
		     <% = cfCompareToChecked(apintHacchuSoushinKubun, P_CON_SOUSHIN_KUBUN_UNSENT_ONLY) %>
		     />
		    <label for="intHacchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>">未送信のみ</label>
		</td>
		<td class="cell_header">受注確定書送信</td>
		<td class="cell_field">
		    <input type="radio" value="<%=P_CON_SOUSHIN_KUBUN_ALL %>" name="intJuchuSoushinKubun" 
		     id="intJuchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_ALL %>" 
		     <% = cfCompareToChecked(apintJuchuSoushinKubun, P_CON_SOUSHIN_KUBUN_ALL) %>
		     />
		    <label for="intJuchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_ALL %>">全て</label>
		    <input type="radio" value="<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>" name="intJuchuSoushinKubun" 
		     id="intJuchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>" 
		     <% = cfCompareToChecked(apintJuchuSoushinKubun, P_CON_SOUSHIN_KUBUN_UNSENT_ONLY) %>
		     />
		    <label for="intJuchuSoushinKubun_<%=P_CON_SOUSHIN_KUBUN_UNSENT_ONLY %>">未送信のみ</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			食材コード
		</td>
		<td class="cell_field" colspan="3">
			<label for="intShokuzaiCodeShiteiKubun_<%=P_CON_SHOKUZAI_CODE_JISHA%>">
				<input type="radio" name="intShokuzaiCodeShiteiKubun"
				 id="intShokuzaiCodeShiteiKubun_<%=P_CON_SHOKUZAI_CODE_JISHA%>"
				 value="<%=P_CON_SHOKUZAI_CODE_JISHA%>"
				 <% = cfCompareToChecked(apintShokuzaiCodeKubun, P_CON_SHOKUZAI_CODE_JISHA) %>
				 />自社コード
			</label>
			<label for="intShokuzaiCodeShiteiKubun_<%=P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI%>">
				<input type="radio" name="intShokuzaiCodeShiteiKubun"
				 id="intShokuzaiCodeShiteiKubun_<%=P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI%>"
				 value="<%=P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI%>"
				 <% = cfCompareToChecked(apintShokuzaiCodeKubun, P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI) %>
				 />企業食材コード
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3">
			<div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShokuzaiCodeFrom %>" />
			</div>
			<div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strShokuzaiCode" class="txtCode"><% = apstrShokuzaiCode %></textarea>
				<input type="hidden" id="strShokuzaiCodeTemp" />
			</div>
			<div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShokuzaiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intShokuzaiCodeShiteiMethod" class="rdoShiteiMethod"
					 id="intShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	</table>
	<br />
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr><td class="cell_header cell_center" colspan="2" >明細表示条件</tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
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
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field" style="padding: 3px;">
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_DENPYONUMBER%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_DENPYONUMBER%>"
				 value="<%=P_CON_DISPLAY_ORDER_DENPYONUMBER%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_DENPYONUMBER) %>
				 />伝票番号
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_HACCHUSAKI%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_HACCHUSAKI%>"
				 value="<%=P_CON_DISPLAY_ORDER_HACCHUSAKI%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_HACCHUSAKI) %>
				 />発注先
			</label>
			<label for="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_NOUHINSAKI%>">
				<input type="radio" name="intDisplayOrder"
				 id="intDisplayOrder_<%=P_CON_DISPLAY_ORDER_NOUHINSAKI%>"
				 value="<%=P_CON_DISPLAY_ORDER_NOUHINSAKI%>"
				 <% = cfCompareToChecked(apintDisplayOrder, P_CON_DISPLAY_ORDER_NOUHINSAKI) %>
				 />納品先
			</label>
			
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" />
	</div>
	
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="hidMeisaiType"		name="hidMeisaiType" value ="<%= apintMeisaiType%>"><%'明細表示タイプ %>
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

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 送信処理用
'--------------------------------------------------
%>
<div id="divTransmit" style="height:auto;">
</div>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<br />
<div id="divMeisai" style="height:auto;">
<%
If apintBackFlg = 1 Then
    Call asCreateHtml_MeisaiSearch(P_CON_CREATE_MEISAI_CALL_KUBUN_BACK, apintMeisaiType)
End If
%>
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idTransmitLayer" class="PopupWrapper">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left; color:blue;" >&gt;&gt;</div>
		<div style="float: left;"><%=P_CON_TITLE_LAYER %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="idTransmitLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idTransmitStatus_DescriptionLayer" class="PopupWrapper">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left; color:blue;" >&gt;&gt;</div>
		<div style="float: left;"><%=P_CON_TITLE_LAYER_STATUS %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="DescriptionMeisai" style="margin-top: 10px;">
	<%Call asCreateHtml_TransmitStatus() %>
	</div>
</div>

<%
'中帳合検索レイヤー用
Call csCreateHacchuMotoShiiresakiSearchLayerHtml_TN(False)
'企業検索レイヤー用
Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
'店舗検索レイヤー用
Call csCreateShiiresakiHacchuTenpoSearchLayerHtml_TN(False)

End Sub


Sub asCreateHtml_TransmitStatus()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiInsert_Layer()
'*  機能概要    : 送信ステータスレイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************

%>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <colgroup>
		    <col width="120px">
		    <col width="*">
	    </colgroup>
	    <tr>
		    <td class="cell_header cell_center">
		        送信不要
		    </td>
		    <td class="cell_field" nowrap>
		        発注先の連絡方法設定が送信不要（送信不可）
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header cell_center">
		        送信済
		    </td>
		    <td class="cell_field" nowrap>
		        発注情報送信済み(再送信可)
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header cell_center">
		        手動送信
		    </td>
		    <td class="cell_field" nowrap>
		        発注先の連絡方法設定が手動送信（送信不可）
		    </td>
	    </tr>
	</table>
<%
End Sub
%>
