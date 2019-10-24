<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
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
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="95px">
		<col width="290px">
		<col width="80px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			食材コード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="txtShokuzaiCodeFrom" name="txtShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="13"
				 value="<% = apstrShokuzaiCodeFrom %>" />
			</div>
			<div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="txtShokuzaiCode" name="txtShokuzaiCode" class="txtCode"><% = apstrShokuzaiCode %></textarea>
				<input type="hidden" id="txtShokuzaiCodeTemp" />
			</div>
			<div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="txtShokuzaiCodeTo" name="txtShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="13"
				 value="<% = apstrShokuzaiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_RANGE) %>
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
			<input type="text" id="txtShokuzaiName" name="txtShokuzaiName" class="txtName" maxlength="50"
			 value="<% = apstrShokuzaiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			規格
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="txtKikaku" name="txtKikaku" class="txtName" maxlength="20"
			 value="<% = apstrKikaku %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			大分類
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDaiBunrui" name="selDaiBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="selDaiBunrui_InitValue" value="<% = apintDaiBunrui %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			中分類
		</td>
		<td class="cell_field">
			<select id="selChuBunrui" name="selChuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="selChuBunrui_InitValue"   value="<% = apintChuBunrui %>">
			<input type="hidden" id="selChuBunrui_IdDaiBunrui" value="selDaiBunrui">
		</td>
		<td class="cell_header">
			小分類
		</td>
		<td class="cell_field">
			<select id="selShoBunrui" name="selShoBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="selShoBunrui_InitValue"   value="<% = apintShoBunrui %>">
			<input type="hidden" id="selShoBunrui_IdDaiBunrui" value="selDaiBunrui">
			<input type="hidden" id="selShoBunrui_IdChuBunrui" value="selChuBunrui">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先コード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idShiiresakiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="txtShiiresakiCodeFrom" name="txtShiiresakiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeFrom %>" />
			</div>
			<div id="idShiiresakiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="txtShiiresakiCode" name="txtShiiresakiCode" class="txtCode"><% = apstrShiiresakiCode %></textarea>
				<input type="hidden" id="txtShiiresakiCodeTemp" />
			</div>
			<div id="idShiiresakiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="txtShiiresakiCodeTo" name="txtShiiresakiCodeTo" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_RANGE) %>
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
			<input type="text" id="txtShiiresakiName" name="txtShiiresakiName" class="txtName" maxlength="50"
			 value="<% = apstrShiiresakiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			直倉区分
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_ALL%>">
				<input type="radio" name="rdoChokuKuraKubun"
				 id="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_ALL%>"
				 value="<%=P_CON_CHOKU_KURA_KUBUN_ALL%>"
				 <% = cfCompareToChecked(apintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_ALL) %>
				 />全て
			</label>
			<label for="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_CHOKUSOU%>">
				<input type="radio" name="rdoChokuKuraKubun"
				 id="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_CHOKUSOU%>"
				 value="<%=P_CON_CHOKU_KURA_KUBUN_CHOKUSOU%>"
				 <% = cfCompareToChecked(apintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_CHOKUSOU) %>
				 />直送
			</label>
			<label for="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_KURADASHI%>">
				<input type="radio" name="rdoChokuKuraKubun"
				 id="rdoChokuKuraKubun_<%=P_CON_CHOKU_KURA_KUBUN_KURADASHI%>"
				 value="<%=P_CON_CHOKU_KURA_KUBUN_KURADASHI%>"
				 <% = cfCompareToChecked(apintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_KURADASHI) %>
				 />倉出
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			取扱終了食材
		</td>
		<td class="cell_field">
			<label for="chkIncludeDiscon">
				<input type="checkbox" name="chkIncludeDiscon" id="chkIncludeDiscon" value="1"
				 <% = cfIIf(apblnIncludeDiscon, "checked", "") %>
				 />含む
			</label>
		</td>
		<td class="cell_header">
			基準日
		</td>
		<td class="cell_field">
			<select id="selKijunDate_Y" name="selKijunDate_Y">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, Left(apstrKijunDate, 4), NULL) %>
			</select>年
			<select id="selKijunDate_M" name="selKijunDate_M">
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrKijunDate, 6, 2), NULL) %>
			</select>月
			<select id="selKijunDate_D" name="selKijunDate_D">
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrKijunDate, 9, 2), NULL) %>
			</select>日
			<span id="idKijunDate_Weekday">　</span>
			<img name="imgKijunDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDisplayCount" name="selDisplayCount" class="selNum3">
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
		<td class="cell_field" colspan="3">
			<label for="rdoSortOrder_<%=P_CON_SORT_ORDER_SHOKUZAI%>">
				<input type="radio" name="rdoSortOrder"
				 id="rdoSortOrder_<%=P_CON_SORT_ORDER_SHOKUZAI%>"
				 value="<%=P_CON_SORT_ORDER_SHOKUZAI%>"
				 <% = cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_SHOKUZAI) %>
				 />食材コード
			</label>
			<label for="rdoSortOrder_<%=P_CON_SORT_ORDER_SHIIRESAKI%>">
				<input type="radio" name="rdoSortOrder"
				 id="rdoSortOrder_<%=P_CON_SORT_ORDER_SHIIRESAKI%>"
				 value="<%=P_CON_SORT_ORDER_SHIIRESAKI%>"
				 <% = cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_SHIIRESAKI) %>
				 />仕入先コード
			</label>
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" title="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="0">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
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
<div id="idNewLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">新規登録食材コード入力</div>
		</div>
	</div>
	<div id="idNewLayerMeisai" style="margin-top: 10px;">
		<% Call asCreateHtml_New_layer() %>
	</div>
</div>
<div id="idFoodInfoLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">仕入先食材情報設定</div>
		</div>
	</div>
	<div id="idFoodInfoLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'発注先仕入先検索レイヤー用
Call csCreateHacchuSakiShiiresakiSearchLayerHtml_TN(True)
%>

<%
End Sub

Sub asCreateHtml_New_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_New_layer()
'*  機能概要    : レイヤ内HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
Dim xIdx
Dim xTitle

xTitle = ""
If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then
    xTitle = "旧"
End If

%>
新規登録対象食材の食材コードを改行区切りで入力して、『検索』を押下してください。
<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="115px">
	<col width="*">
</colgroup>
<tr>
	<td class="sub_cell_header cell_left">
		食材コード
	</td>
	<td class="sub_cell_field cell_left">
		<textarea id="txtShokuzaiCode_NewLayer" style="width: 300px; height: 75px;"></textarea>
		<input type="hidden" id="txtShokuzaiCodeTemp_NewLayer" />
	</td>
</tr>
<tr>
	<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
		<span class="LayerTitle"><%= xTitle %>発注先仕入先</span>
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		<input type="hidden" class="Id_TextField" value="txtShiiresakiCode_Input" />
		<input type="hidden" class="LayerTop" value="" />
		<input type="hidden" class="LayerLeft" value="" />
	</td>
	<td class="sub_cell_field cell_left">
		<table width="100%">
		<tr>
			<td width="125px">
				<input type="text" id="txtShiiresakiCode_Input" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_IdLabel"   value="txtShiiresakiCode_Input_Label">
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_IdSelect"  value="selShiiresakiCode_Input">
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_InitValue" value="0">
			</td>
			<td>
				<span id="txtShiiresakiCode_Input_Label"></span>
				<select id="selShiiresakiCode_Input" style="display:none;width:100%">
					<option value="" selected></option>
				</select>
			</td>
		</tr>
		</table>
	</td>
</tr>
<% If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then %>
<tr>
	<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
		<span class="LayerTitle">新発注先仕入先</span>
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		<input type="hidden" class="Id_TextField" value="txtShiiresakiCode_Input_New" />
		<input type="hidden" class="LayerTop" value="" />
		<input type="hidden" class="LayerLeft" value="" />
	</td>
	<td class="sub_cell_field cell_left">
		<table width="100%">
		<tr>
			<td width="125px">
				<input type="text" id="txtShiiresakiCode_Input_New" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_New_IdLabel"   value="txtShiiresakiCode_Input_New_Label">
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_New_IdSelect"  value="selShiiresakiCode_Input_New">
				<input type="hidden" aspitignore="true" id="txtShiiresakiCode_Input_New_InitValue" value="0">
			</td>
			<td>
				<span id="txtShiiresakiCode_Input_New_Label"></span>
				<select id="selShiiresakiCode_Input_New" style="display:none;width:100%">
					<option value="" selected></option>
				</select>
			</td>
		</tr>
		</table>
	</td>
</tr>
<% End If %>
<tr>
	<td class="sub_cell_header cell_left">
		直倉区分
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selChokuKuraKubun_NewLayer">
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU %>" <% = cfCompareToSelected(P_CON_CHOKU_KURA_KUBUN_CHOKUSOU, P_CON_CHOKU_KURA_KUBUN_CHOKUSOU) %>>直送</option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_KURADASHI %>" <% = cfCompareToSelected(P_CON_CHOKU_KURA_KUBUN_CHOKUSOU, P_CON_CHOKU_KURA_KUBUN_KURADASHI) %>>倉出</option>
		</select>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		表示件数
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selDisplayCount_NewLayer">
		<% For xIdx = 0 To UBound(aparrMaxCount) %>
			<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(P_CON_MAX_COUNT_DEFAULT, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		<% Next %>
		</select>
		件
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		表示順
	</td>
	<td class="sub_cell_field cell_left">
		<label for="rdoSortOrder_NewLayer_<%=P_CON_SORT_ORDER_SHOKUZAI%>">
			<input type="radio" name="rdoSortOrder_NewLayer"
			 id="rdoSortOrder_NewLayer_<%=P_CON_SORT_ORDER_SHOKUZAI%>"
			 value="<%=P_CON_SORT_ORDER_SHOKUZAI%>"
			 <% = cfCompareToChecked(P_CON_SORT_ORDER_SHOKUZAI, P_CON_SORT_ORDER_SHOKUZAI) %>
			 />食材コード
		</label>
		<label for="rdoSortOrder_NewLayer_<%=P_CON_SORT_ORDER_STATUS%>">
			<input type="radio" name="rdoSortOrder_NewLayer"
			 id="rdoSortOrder_NewLayer_<%=P_CON_SORT_ORDER_STATUS%>"
			 value="<%=P_CON_SORT_ORDER_STATUS%>"
			 <% = cfCompareToChecked(P_CON_SORT_ORDER_SHOKUZAI, P_CON_SORT_ORDER_STATUS) %>
			 />商品情報取得結果
		</label>
	</td>
</tr>
</table>
	<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" name="imgSearch_NewLayer" class="img_button img_right" style="margin: 10px 10px 0px 0px;"
	 alt="検索" title="検索" />
	<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" name="imgClear_NewLayer" class="img_button img_right" style="margin: 10px 10px 0px 0px;"
	 alt="クリア" title="クリア" />
<%
End Sub
%>
