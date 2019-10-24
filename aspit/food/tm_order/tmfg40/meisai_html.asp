<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="250px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			表示条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			表示件数
		</td>
		<td class="cell_field" colspan="3">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki">
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngKigyoCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngKigyoCd" class="sel_100per" size="1">
			</select>
			<input type="hidden" aspitignore="true" id="lngKigyoCd_FlagNoSelect"  value="0">
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header_search <% = cfIIf(apstrWkComType <> CON_SIIRE, "KigyoShokuzaiSearchAreaOpener_Param", "KigyoShokuzaiSearchAreaOpener_Shiiresaki") %>">
			食材指定
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_Label"  value="strKigyoShokuzaiLabel" />
			<input type="hidden" aspitignore="true" class="Id_Value"  value="strKigyoShokuzaiCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
			<% If apstrWkComType = CON_HONBU Then %>
			<input type="hidden" aspitignore="true" class="ExcludeHanseihinHacchuDisabled" value="1" />
			<% End If %>
			<% If apstrWkComType = CON_SIIRE Then %>
			<input type="hidden" aspitignore="true" class="Id_Kigyo"  value="lngKigyoCd" />
			<% End If %>
		</td>
		<td class="cell_field" colspan="3">
			<span id="strKigyoShokuzaiLabel"></span>
			<input type="hidden" id="strKigyoShokuzaiCd" value="" />
		</td>
	</tr>
	<% If apstrWkComType <> CON_TENPO Then %>
	<tr>
		<td class="cell_header2">
			表示順
		</td>
		<td class="cell_field" colspan="3">
			<% If apstrWkComType = CON_SIIRE Then %>
			<label for="intSortOrder_<%=P_CON_SORT_ORDER_EIGYOSHO_CD%>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<%=P_CON_SORT_ORDER_EIGYOSHO_CD%>"
				 value="<%=P_CON_SORT_ORDER_EIGYOSHO_CD%>"
				 checked
				 />営業所CD
			</label>
			<% End If %>
			<label for="intSortOrder_<%=P_CON_SORT_ORDER_GYOTAI_CD%>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<%=P_CON_SORT_ORDER_GYOTAI_CD%>"
				 value="<%=P_CON_SORT_ORDER_GYOTAI_CD%>"
				 <% = cfCompareToChecked(apstrWkComType, CON_HONBU) %>
				 />業態CD
			</label>
			<label for="intSortOrder_<%=P_CON_SORT_ORDER_TENPO_CD%>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<%=P_CON_SORT_ORDER_TENPO_CD%>"
				 value="<%=P_CON_SORT_ORDER_TENPO_CD%>"
				 />店舗CD
			</label>
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			絞込条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			基準日
		</td>
		<td class="cell_field" colspan="3">
			<select id="dateKijunDate_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijunDate), NULL) %>
			</select>年
			<select id="dateKijunDate_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijunDate), NULL) %>
			</select>月
			<select id="dateKijunDate_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijunDate), NULL) %>
			</select>日
			<span id="dateKijunDate_W">　</span>
			<img id="imgKijunDate_Calender" name="imgKijunDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgKijunDate_Calender_Disabled" src="<%= G_CON_IMG_CALENDER_DIS %>" class="imgCalender nodisp" />
		</td>
	</tr>	
		<td class="cell_header2">
			発注仕入取扱区分
		</td>
	<% If apblnEnabledZaiko Then %>
		<td class="cell_field">
	<% ELSE %>
		<td class="cell_field" colspan="3">
	<% End If %>
			<label for="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>">
				<input type="radio" name="intToriatsukaiKubun"
				 id="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>"
				 checked
				 />使用中
			</label>
			<label for="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>">
				<input type="radio" name="intToriatsukaiKubun"
				 id="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 />終了分
			</label>
			<label for="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_ALL%>">
				<input type="radio" name="intToriatsukaiKubun"
				 id="intToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_ALL%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_ALL%>"
				 />全件
			</label>
		</td>
	<% If apblnEnabledZaiko Then %>
		<td class="cell_header2">
			在庫棚卸取扱区分
		</td>
		<td class="cell_field">
			<label for="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>">
				<input type="radio" name="intZaikoToriatsukaiKubun"
				 id="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_USABLE%>"
				 checked
				 />使用中
			</label>
			<label for="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>">
				<input type="radio" name="intZaikoToriatsukaiKubun"
				 id="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 />終了分
			</label>
			<label for="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_ALL%>">
				<input type="radio" name="intZaikoToriatsukaiKubun"
				 id="intZaikoToriatsukaiKubun_<%=G_CON_TORIATSUKAI_KUBUN_ALL%>"
				 value="<%=G_CON_TORIATSUKAI_KUBUN_ALL%>"
				 />全件
			</label>
		</td>
	<% End If %>
	</tr>
	<% If apstrWkComType = CON_HONBU Then %>
	<tr>
		<td class="cell_header2">
			業態名
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="strGyotaiCd" name="strGyotaiCd" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" aspitignore="true" id="strGyotaiCd_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="strGyotaiCd_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="strGyotaiCd_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="cell_header2">
			地区名
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="strChikuCd" name="strChikuCd" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" aspitignore="true" id="strChikuCd_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="strChikuCd_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="strChikuCd_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	<% End If %>
	<% If apstrWkComType <> CON_TENPO Then %>
	<tr>
		<td class="cell_header2">
			店舗コード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idTenpoCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="strTenpoCodeFrom" class="txtAlphabet txtNum8" maxlength="4"
				 value="" />
			</div>
			<div id="idTenpoCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="strTenpoCode" class="txtCode"></textarea>
				<input type="hidden" id="strTenpoCodeTemp" />
			</div>
			<div id="idTenpoCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="strTenpoCodeTo" class="txtAlphabet txtNum8" maxlength="4"
				 value="" disabled />
			</div>
			<div class="left">
				<label for="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="intTenpoCodeMethod"
					 id="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
					 checked
					 />値指定
				</label>
				<label for="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="intTenpoCodeMethod"
					 id="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					 />複数指定
				</label>
				<label for="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="intTenpoCodeMethod"
					 id="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 />前方一致
				</label>
				<label for="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="intTenpoCodeMethod"
					 id="intTenpoCodeMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			店舗名称
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="strTenpoName" class="txtName" maxlength="50"
			 value="<% = apstrTenpoName %>" />
			＊
		</td>
	</tr>
	<% If apblnEnabledFcKubun Then %>
	<tr>
		<td class="cell_header2">
			FC区分
		</td>
		<td class="cell_field" colspan="3">
			<label for="intFcKubun_<%=P_CON_FC_KUBUN_DIRECT%>">
				<input type="radio" name="intFcKubun"
				 id="intFcKubun_<%=P_CON_FC_KUBUN_DIRECT%>"
				 value="<%=P_CON_FC_KUBUN_DIRECT%>"
				 checked
				 />直営
			</label>
			<label for="intFcKubun_<%=P_CON_FC_KUBUN_FC%>">
				<input type="radio" name="intFcKubun"
				 id="intFcKubun_<%=P_CON_FC_KUBUN_FC%>"
				 value="<%=P_CON_FC_KUBUN_FC%>"
				 />FC
			</label>
			<label for="intFcKubun_<%=P_CON_FC_KUBUN_ALL%>">
				<input type="radio" name="intFcKubun"
				 id="intFcKubun_<%=P_CON_FC_KUBUN_ALL%>"
				 value="<%=P_CON_FC_KUBUN_ALL%>"
				 />全店
			</label>
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header2" rowspan="<% = cfIIf(apstrWkComType = CON_SIIRE, 3, 2) %>">
			絞込条件
		</td>
		<td class="cell_field" colspan="3">
			<label for="blnIncludeTenpoOrderbook">
				<input type="checkbox" id="blnIncludeTenpoOrderbook" value="1"
				 />オーダーブックに登録がある店舗のみ出力
			</label>
			<% If apblnEnabledOBKubun Then %>
			(<label for="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_HACCHU %>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_HACCHU %>"
				 value="<%= P_CON_ORDERBOOK_KUBUN_HACCHU %>"
				 />発注用
			</label>
			<label for="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_ZAIKO %>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_ZAIKO %>"
				 value="<%= P_CON_ORDERBOOK_KUBUN_ZAIKO %>"
				 />在庫用
			</label>
			<label for="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_ANY %>">
				<input type="radio" name="intOrderbookKubun"
				 id="intOrderbookKubun_<%= P_CON_ORDERBOOK_KUBUN_ANY %>"
				 value="<%= P_CON_ORDERBOOK_KUBUN_ANY %>"
				 checked
				 />いずれか
			</label>)
			<% End If %>			
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3">
			<label for="blnExcludeDisconTenpo">
				<input type="checkbox" id="blnExcludeDisconTenpo" value="1"
				 checked
				 />取引終了店舗を出力しない
			</label>
		</td>
	</tr>
	<% End If %>
	<% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_field" colspan="3">
			<label for="intTorihikiUmuKubun_<%=P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO%>">
				<input type="radio" name="intTorihikiUmuKubun"
				 id="intTorihikiUmuKubun_<%=P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO%>"
				 value="<%=P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO%>"
				 <% = cfCompareToChecked(apintTorihikiUmuKubun, P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO) %>
				 />自営業所と取引設定有り
			</label>
			<label for="intTorihikiUmuKubun_<%=P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI%>">
				<input type="radio" name="intTorihikiUmuKubun"
				 id="intTorihikiUmuKubun_<%=P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI%>"
				 value="<%=P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI%>"
				 <% = cfCompareToChecked(apintTorihikiUmuKubun, P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI) %>
				 />自仕入先と取引設定有り
			</label>
		</td>
	</tr>
	<% End If %>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	<input type="hidden" id="blnEnabledZaiko" value="<% = cfIIf(apblnEnabledZaiko, 1, 0) %>">
	<%
	If Not apblnEnabledZaiko Then
	%>
	<input type="hidden" id="blnToriatsukai_Hacchu" value="1">
	<input type="hidden" id="blnToriatsukai_Zaiko" value="0">
	<%
	End If
	Select Case apstrWkComType
	Case CON_HONBU
	%>
	<input type="hidden" id="lngKigyoCd" value="<% = aplngLogonKigyoCd %>">
	<input type="hidden" id="intTorihikiUmuKubun" value="0">
	<%
	Case CON_TENPO
	%>
	<input type="hidden" id="intFcKubun" value="<% = P_CON_FC_KUBUN_ALL %>">
	<input type="hidden" id="intOrderbookKubun" value="<% = P_CON_ORDERBOOK_KUBUN_ANY %>">
	<%
	Case CON_SIIRE
	%>
	<input type="hidden" id="strGyotaiCd" value="0">
	<input type="hidden" id="strChikuCd" value="0">
	<%
	End Select
	If Not apblnEnabledFcKubun Then
	%>
	<input type="hidden" id="intFcKubun" value="<% = P_CON_FC_KUBUN_ALL %>">
	<%
	End If
	If Not apblnEnabledOBKubun Then
	%>
	<input type="hidden" id="intOrderbookKubun" value="<% = P_CON_ORDERBOOK_KUBUN_ANY %>">
	<%
	End If
	%>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"              name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_MstReferType"      name="Common_MstReferType"              value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"      name="Select_Common_LogonKigyoCd"       value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"       name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd" name="Select_Common_LogonShiiresakiCd"  value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   name="Select_Common_LogonEigyoshoCd"    value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"        name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"          name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">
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
<div id="idInsertLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">食材選択</div>
		</div>
	</div>
	<div id="idInsertLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
Select Case apstrWkComType
Case CON_HONBU,CON_TENPO
	'食材検索レイヤー用
	Call csCreateKigyoShokuzaiSearchLayerHtml_Param(False)
Case CON_SIIRE
	'企業検索レイヤー用
	Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
	'食材検索レイヤー用
	Call csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki(False)
End Select
%>

<%
End Sub
%>
