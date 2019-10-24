<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<!--
【prototype】▼情報表示部DIV▼<br>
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
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
【prototype】▼検索条件入力部DIV▼<br>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="200px">
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'PrototypeCode')">
				コード
			</span>
		</td>
		<td class="cell_field" colspan="3">
			<div id="idPrototypeCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strPrototypeCodeFrom" class="txtAlphabet txtNum8" maxlength="8"
				 value="<% = apstrPrototypeCodeFrom %>" />
			</div>
			<div id="idPrototypeCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strPrototypeCode" class="txtCode"><% = apstrPrototypeCode %></textarea>
				<input type="hidden" id="strPrototypeCodeTemp" />
			</div>
			<div id="idPrototypeCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strPrototypeCodeTo" class="txtAlphabet txtNum8" maxlength="8"
				 value="<% = apstrPrototypeCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intPrototypeCodeShiteiMethod"
					 id="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintPrototypeCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intPrototypeCodeShiteiMethod"
					 id="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintPrototypeCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intPrototypeCodeShiteiMethod"
					 id="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintPrototypeCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intPrototypeCodeShiteiMethod"
					 id="intPrototypeCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintPrototypeCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'PrototypeName')">
				名称
			</span>
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="strPrototypeName" class="txtName" maxlength="30"
			 value="<% = apstrPrototypeName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			数量
		</td>
		<td class="cell_field" colspan="3">
			<input type="text" id="lngPrototypeAmount" class="txtNum8" maxlength="8"
			 value="<% = aplngPrototypeAmount %>" />
			以上
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			更新日付
		</td>
		<td class="cell_field" colspan="3">
			<select id="dateUpdateDateFrom_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateFrom), "") %>
			</select>年
			<select id="dateUpdateDateFrom_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateFrom), "") %>
			</select>月
			<select id="dateUpdateDateFrom_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateFrom), "") %>
			</select>日
			<span id="dateUpdateDateFrom_W">　</span>
			<img name="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　～　
			<select id="dateUpdateDateTo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateTo), NULL) %>
			</select>年
			<select id="dateUpdateDateTo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateTo), NULL) %>
			</select>月
			<select id="dateUpdateDateTo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateTo), NULL) %>
			</select>日
			<span id="dateUpdateDateTo_W">　</span>
			<img name="imgUpdateDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field" colspan="1">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td class="cell_header">
			エラー区分
		</td>
		<td class="cell_field" colspan="1">
			<input type="checkbox" id="blnIsError" value="1" <% = cfIIf(apblnIsError, "checked", "") %> />
			検索結果をエラーとする
		</td>
	</tr>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki">
			企業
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
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	※企業はセレクト部品と検索レイヤを表示するサンプルです
	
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
-->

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
<div id="idSettingLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">メール受信設定</div>
		</div>
	</div>
	<div id="idSettingLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)
%>

<%
End Sub
%>
