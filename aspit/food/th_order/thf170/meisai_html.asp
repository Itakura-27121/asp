<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 8.25 直近納品日不具合対応 by安田
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'************************************************************************
	Dim xIdx
	Dim xTenpoHyoji_Select	'店舗表示関係
	Dim xTenpoHyoji_Text	'店舗表示関係
	Dim xTenpoHyoji_HedderCell	'店舗表示関係
	Dim xChuBunrui_Disp		'中分類表示関係
	
	If apstrwkComType = CON_TENPO Then
		xTenpoHyoji_Select     = "display:none;"
		xTenpoHyoji_Text       = "display:block;"
		xTenpoHyoji_HedderCell = "cell_header"
	Else
		xTenpoHyoji_Select     = "display:block;"
		xTenpoHyoji_Text       = "display:none;"
		xTenpoHyoji_HedderCell = "cell_header_search"
	End If
	
	If apShokuzaiChubunruiDisplayFlag Then
		xChuBunrui_Disp = ""	'IE10でレイアウトが崩れるため、"display:block;"ではなく""
	Else
		xChuBunrui_Disp = "display:none;"
	End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

	<div   class="FixedAreaKensakuOpenBtn">
	<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_kensaku_button img_left" onclick="asChangeKensakuDisplay();">
	<%Else%>
	<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_button img_left" onclick="asChangeKensakuDisplay();">
	<%End If%>
	</div>

 	<div  class="FixedAreaKensaku"  >
	<form id="frmKensaku" name="frmKensaku">
	<div id="divKensaku" class="divHedderFrame" style="width:420px;"><!--height:auto; -->
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="90px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan="2">
				発注条件
			</td>
		</tr>
		<tr>
			<td class="<% = xTenpoHyoji_HedderCell%> TenpoSearchAreaOpener" nowrap>
				店舗名
				<%If apstrwkComType <> CON_TENPO Then%>
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
				<%End If%>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<select id="idTenpoSelector" class="sel_100per" style="<%= xTenpoHyoji_Select%>">
				</select>
				<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"         value="<% = apintTenpoIndex%>">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"      value="0">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagHacchuBunrui"  value="0">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"         value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<label style="<% = xTenpoHyoji_Text%>"><% = aplngLogonTempoName%></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				部門名
			</td>
			<td class="cell_field">
				<select id="intBumonCD" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intBumonCD_InitValue"          value="0">
				<input type="hidden" aspitignore="true" id="intBumonCD_FlagNoSelect"       value="1">
				<input type="hidden" aspitignore="true" id="intBumonCD_IdTenpoSelect"      value="idTenpoSelector">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				科目指定
			</td>
			<td class="cell_field">
				<select id="intShiteiKamokuCD" class="sel_100per" <% = apKamokuDisableFlg%>>
				</select>
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_InitValue"          value="0">
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_FlagNoSelect"       value="1">
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_NoSelectLabelType"  value="<%=G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI %>">
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_SummaryKubun"       value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>">
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_CostKubun"          value="<% = G_CON_KAMOKU_SELECT_COST_KUBUN_ALL %>">
				<input type="hidden" aspitignore="true" id="intShiteiKamokuCD_DisplayGyomuKubun"  value="<% = G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				日付指定
			</td>
			<td class="cell_field">
				<label for="intHidukeShitei_<% = P_CON_NOUHINBI_SHITEI%>">
					<input type="radio" name="intHidukeShitei"
					 id="intHidukeShitei_<% = P_CON_NOUHINBI_SHITEI%>" 
					 value="<% = P_CON_NOUHINBI_SHITEI%>" 
					 /><% = apNouhinDateLbl%>
				</label>
				<label for="intHidukeShitei_<% = P_CON_HACCHUBI_SHITEI%>">
					<input type="radio" name="intHidukeShitei"
					 id="intHidukeShitei_<% = P_CON_HACCHUBI_SHITEI%>"
					 value="<% = P_CON_HACCHUBI_SHITEI%>"
					 />発注日
				</label>
				<label for="intHidukeShitei_<% = P_CON_TYOKKINNOUHINBI_SHITEI%>">
					<input type="radio" name="intHidukeShitei"
					 id="intHidukeShitei_<% = P_CON_TYOKKINNOUHINBI_SHITEI%>"
					 value="<% = P_CON_TYOKKINNOUHINBI_SHITEI%>"
					 />直近<% = apNouhinDateLbl%>
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" id="idHidukeShiteiSelectLbl">
				<% = apNouhinDateLbl%>
			</td>
			<td class="cell_field">
				<select id="idNouhinDate_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrReqHatchuSoteibi), Null) %>
				</select>年
				<select id="idNouhinDate_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReqHatchuSoteibi), Null) %>
				</select>月
				<select id="idNouhinDate_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrReqHatchuSoteibi), Null) %>
				</select>日
				<span id="idNouhinDate_W">　</span>
				<img name="imgNouhinDate_Calender" id="imgNouhinDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダー" title="カレンダーを表示します" />
			</td>
		</tr>
		</table>
		
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="90px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan="2">
				表示条件
			</td>
		</tr>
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
			<td class="cell_field">
				<select id="idHyojiJunSelector" name="selHyojiJunSelector" class="sel_100per">
					<% For xIdx = 0 To Ubound(aparrHyojijun,2) %>
					<option value="<% = aparrHyojijun(0,xIdx) %>" <% = cfCompareToSelected(apintHyojiJun, aparrHyojijun(0,xIdx)) %>>
						<% = aparrHyojijun(1,xIdx) %></option>
					<%Next%>
				</select>
				<% For xIdx = 0 To Ubound(aparrHyojijun,2) %>
					<input type="hidden" id="strHyojijunSql_<% = aparrHyojijun(0,xIdx) %>"          value="<% = aparrHyojijun(2,xIdx) %>">
				<%Next%>
				<input type="hidden" id="strHyojijunSql"          value="">
			</td>
		</tr>
		</table>

		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="90px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan="2">
				絞込条件
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				発注分類
			</td>
			<td class="cell_field">
				<select id="idOrderBunruiSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idOrderBunruiSelector_InitValue"          value="0">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_IdTenpoSelect"      value="idTenpoSelector">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_IdBumonSelect"      value="intBumonCD">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_TenpoCD"            value="">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_BumonCD"            value="">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_ShiiresakiCD"       value="0">
	            <input type="hidden" aspitignore="true" id="idOrderBunruiSelector_KiteiYusenFlag"     value="1">
				<input type="hidden" aspitignore="true" id="idOrderBunruiSelector_FlagKeepSelected"   value="1">
	            
	            <input type="hidden" id="intHatchuBunruiTempoGyotaiKubun"   value="0" />	<%'発注分類店舗業態区分%>
				<input type="hidden" id="intHatchuBunruiCD"                 value="0" />	<%'発注分類CD%>
			</td>
		</tr>
		<tr>
			<td class="cell_header_search Shiiresaki_thf020_SearchAreaOpener">
				仕入先名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;">
				<select id="idShiiresakiSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_InitValue"                   value="0">
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_FlagNoSelect"                value="1">
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_ValueType"                   value="<% = G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_Kijunbi"                     value="<% = apstrReqHatchuSoteibi%>">
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_IdTenpoSelect"               value="idTenpoSelector">
				<input type="hidden" aspitignore="true" id="idShiiresakiSelector_TenpoCD"                     value="<%=apintTenpoCD%>">
	            <input type="hidden" aspitignore="true" id="idShiiresakiSelector_WorkCreateDateTime_THF100"   value="<%=apstrReqWorkCreateDateTime_THF100%>">
	            
	            <input type="hidden" id="lngShiiresakiCD"                value="0"> <%'仕入先CD%>
				<input type="hidden" id="intHaisoBumonCD"                value="0"> <%'配送部門CD%>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				配送ﾊﾟﾀｰﾝ
			</td>
			<td class="cell_field">
				<select id="intHaisoPatternCD" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_InitValue"          value="0">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_FlagNoSelect"       value="1">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_ValueType"          value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_IdShiiresakiSelect" value="idShiiresakiSelector">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_IdTenpoSelect"      value="idTenpoSelector">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_KigyoCd"            value="<% = Session("wk_ComCd")%>">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_TenpoCd" 	          value="">
				<input type="hidden" aspitignore="true" id="intHaisoPatternCD_HacchuSoutei" 	  value="<% = apstrReqHatchuSoteibi%>">

			</td>
		</tr>
		
		<tr>
			<td class="cell_header">
				食材大分類
			</td>
			<td class="cell_field">
				<select id="intDaiBunruiCD" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intDaiBunruiCD_FlagNoSelect"       value="1">
			</td>
		</tr>
		<tr style="<% = xChuBunrui_Disp %>">
			<td class="cell_header">
				食材中分類
			</td>
			<td class="cell_field">
				<select id="intChuBunruiCD" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intChuBunruiCD_FlagNoSelect"       value="2">
				<input type="hidden" aspitignore="true" id="intChuBunruiCD_IdDaiBunrui"       value="intDaiBunruiCD">
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="2">
					食材コード
			</td>
			<td class="cell_field">
				<div id="idSyokuzaiCodeText" class="left wrapTxtCodeFrom">
					<input type="text" id="strKigyoShokuzaiCD_From" class="txtAlphabet" maxlength="13" style="width:110px;"
					 value="" />
				</div>
				<div id="idSyokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
					<textarea id="strKigyoShokuzaiCD_Multi" class="txtCode" style="ime-mode: disabled;width:110px;"></textarea>
					<input type="hidden" id="strKigyoShokuzaiCD_MultiTemp" />
				</div>
				<div id="idSyokuzaiCodeTextTo" class="left wrapTxtCodeTo">
					　～　<input type="text" id="strKigyoShokuzaiCD_To" class="txtAlphabet" maxlength="13" style="width:110px;" value="" disabled />
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<label for="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE_THF170%>">
					<input type="radio" name="intShokuzaiCDShiteiMethod"
					 id="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE_THF170%>"
					 value="<%=G_CON_SHITEI_METHOD_VALUE_THF170%>"
					 <% = cfCompareToChecked(apintShokuzaiCDShiteiMethod, G_CON_SHITEI_METHOD_VALUE_THF170) %>
					 />値指定
				</label>
				<label for="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE_THF170%>">
					<input type="radio" name="intShokuzaiCDShiteiMethod"
					 id="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE_THF170%>"
					 value="<%=G_CON_SHITEI_METHOD_MULTIPLE_THF170%>"
					 <% = cfCompareToChecked(apintShokuzaiCDShiteiMethod, G_CON_SHITEI_METHOD_MULTIPLE_THF170) %>
					 />複数指定
				</label>
				<label for="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170%>">
					<input type="radio" name="intShokuzaiCDShiteiMethod"
					 id="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170%>"
					 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170%>"
					 <% = cfCompareToChecked(apintShokuzaiCDShiteiMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170) %>
					 />前方一致
				</label>
				<label for="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE_THF170%>">
					<input type="radio" name="intShokuzaiCDShiteiMethod"
					 id="intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE_THF170%>"
					 value="<%=G_CON_SHITEI_METHOD_RANGE_THF170%>"
					 <% = cfCompareToChecked(apintShokuzaiCDShiteiMethod, G_CON_SHITEI_METHOD_RANGE_THF170) %>
					 />範囲指定
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
					食材名称
			</td>
			<td class="cell_field">
				＊
				<input type="text" id="strKigyoSyokuzaiName" class="txtName" maxlength="50" style="width:250px"
				 value="" />
				＊
			</td>
		</tr>
		</table>
		<div style="width: 100%">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 5px;"
			 alt="入力リセット" title="入力リセット" />
		</div>
	
	    <%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
		<%'共通セレクトボックス・レイヤー用hidden項目 %>
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrReqHatchuSoteibi %>" />	<!--基点日：発注想定日-->
		<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
		<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
		<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
		<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
		<input type="hidden" id="intShoriMode"   value="" />
		
		<%'Ajax引き継ぎ用%>
		<input type="hidden" id="lngSaidaiKensu"       name="lngSaidaiKensu"       value="<%= apMaxDisplayCount %>" />	    <%'最大抽出件数%>

	</div>
	</form>
	</div>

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
	<div id="divMeisai">
	</div>
	<div id="divMeisaiDummy">
	</div>
	
	<!--アクションログ出力用ダミー項目-->
	<div id='idDummyForActionLog'></div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'商品情報表示レイヤー用
Call csCreate_SafetyFoodInfoLayer_Html(True,cfGetDeviceTypeWithoutOS())
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(False)
%>

<%
End Sub
%>
