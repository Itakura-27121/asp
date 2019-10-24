<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*  更新履歴    : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xIdx
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<!--表示件数 -->
	<tr>
	    <td width="15%" class="cell_header">
		    表示件数
	    </td>
	    <td class="cell_field">
		    <select id="idSelKensu" name="selKensu" class="selNum3">
		    <%
		    For xIdx = 5 To 25 Step 5 
		    %>
			    <option value="<%= xIdx %>"><%= xIdx %></option>
		    <%
		    Next
		    %>
			    <option value="50"	>50</option>
			    <option value="100"	>100</option>
		    </select>&nbsp;件
	    </td>
	</tr>
	<!--仕入日 -->
    <tr>
		<td class="cell_header" rowspan="2">
			仕入日
		</td>
		<td class="cell_field">
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_SINGLE %>"  value="<%=P_CON_KIKAN_SINGLE %>"       ><label for="rdoKikan_<%=P_CON_KIKAN_SINGLE %>">単日指定</label>
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_RANGE %>"   value="<%=P_CON_KIKAN_RANGE %>" checked><label for="rdoKikan_<%=P_CON_KIKAN_RANGE %>" >範囲指定</label>
		</td>
	</tr>
    <tr>
		<td class="cell_field">
	        <!--仕入日(From) -->
			<div id="idKikanArea_F" class="left">
				<% '--- 年 %>
				<% If Trim(CStr(Session("ComType"))) = 1 Then %>
                    <input type="text" id="idSelYear_From" name="selYear_From" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi_From();" style="vertical-align: middle;">
				<%Else %>
				    <select id="idSelYear_From" name="selYear_From"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubi_From()">
				        <% Call csMakeNumberListStep(xYear - 2, xYear + 2, 1, 4, Cstr(xYear), Null, false) %>
				    </select>
				<%End If %>
				年
				<% '--- 月 %>
				<select id="idSelMonth_From" name="selMonth_From" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_From()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				月
				<% '--- 日 %>
				<select id="idSelDay_From" name="selDay_From" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_From()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				日
				<% '--- 曜日、カレンダ %>
				<span id="idYoubi_From"></span>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idSelYear_From','idSelMonth_From','idSelDay_From','仕入日From','',afGetYoubi_From,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
			</div>
    	    <!--仕入日(To) -->
			<div id="idKikanArea_T" class="left">
			    &nbsp;&nbsp;～&nbsp;&nbsp;
				<% '--- 年 %>
				<% If Trim(CStr(Session("ComType"))) = 1 Then %>
                    <input type="text" id="idSelYear_To" name="selYear_To" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi_To();" style="vertical-align: middle;">
				<%Else %>
				    <select id="idSelYear_To" name="selYear_To"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubi_To()">
				        <% Call csMakeNumberListStep(xYear - 2, xYear + 2, 1, 4, Cstr(xYear), Null, false) %>
				    </select>
				<%End If %>
				年
				<% '--- 月 %>
				<select id="idSelMonth_To" name="selMonth_To" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_To()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				月
				<% '--- 日 %>
				<select id="idSelDay_To" name="selDay_To" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_To()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				日
				<% '--- 曜日、カレンダ %>
				<span id="idYoubi_To"></span>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" id="imgCalendarOn" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idSelYear_To','idSelMonth_To','idSelDay_To','仕入日To','',afGetYoubi_To,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
			    <img src="<%=G_CON_IMG_CALENDER_DIS %>" id="imgCalendarOff" valign="middle" class="imgCalender" />
			</div>
		</td>
	</tr>
	<!--企業(ザーログイン時のみ) -->
	<%If apintFcMode = G_CON_FC_MODE_SER Then %>
	    <tr>
		    <td class="cell_header" nowrap>
			    企業名（E）
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
			    </select>
	            <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
	            <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
		    </td>
	    </tr>
	<%End If %>
    <!--店舗名(店舗ログイン時以外) -->
	<%If apstrWkComType <> CON_TENPO Then %>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
	            店舗名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
	            </select>
	            <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            </td>
        </tr>
    <%End If %>
    <!--部門名 -->
    <tr>
	    <td class="cell_header nowrap">
		    部門名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idBumonSelector" name="selBumon" class="sel_MeisaiTenpo">
		    </select>
		    <input type="hidden" id="idBumonSelector_InitValue"       value="<% = 0 %>">
		    <input type="hidden" id="idBumonSelector_ValueType"       value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
	    </td>
    </tr>
    <!--仕入先名 -->
    <tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
		    仕入先名
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_MeisaiTenpo">
			</select>
		    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
        </td>
    </tr>
    <!--配送パターン名 -->
    <tr>
	    <td class="cell_header nowrap">
		    配送パターン名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idHaisouPatternSelector" name="selHaisouPattern" class="sel_MeisaiTenpo">
		    </select>
		    <input type="hidden" id="idHaisouPatternSelector_InitValue"         value="<% = -999 %>">
		    <input type="hidden" id="idHaisouPatternSelector_FlagNoSelect"      value="2">
		    <input type="hidden" id="idHaisouPatternSelector_ValueType"         value="0">
		    <input type="hidden" id="idHaisouPatternSelector_IdShiiresakiSelect"  value="idShiiresakiSelector">
		    <input type="hidden" id="idHaisouPatternSelector_CouplingType"      value=0>
		    <input type="hidden" id="idHaisouPatternSelector_SpecialValueType"  value=1>
	    </td>
    </tr>
    <!--金額表示区分(店舗ログイン時以外且つ、金額表示区分がONの時表示) -->
	<%If apstrWkComType <> CON_TENPO and apintKingakuFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            金額表示区分
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoKingaku" id="rdoKingaku_<%=P_CON_KINGAKU_HONBU %>"   value="<%=P_CON_KINGAKU_HONBU %>" checked><label for="rdoKingaku_<%=P_CON_KINGAKU_HONBU %>"  >本部仕入金額</label>
	            <input type="radio" name="rdoKingaku" id="rdoKingaku_<%=P_CON_KINGAKU_TENPO %>"   value="<%=P_CON_KINGAKU_TENPO %>"        ><label for="rdoKingaku_<%=P_CON_KINGAKU_TENPO %>"  >店舗仕入金額</label>
            </td>
        </tr>
    <%End If %>
    <!--伝票番号 -->
    <tr>
        <td class="cell_header" nowrap>
	        伝票番号
        </td>
        <td class="cell_field" nowrap>
            <table style="width:95%;">
            <tr>
                <td width="78%">
		            <div style="width:110px;" class="left">
		                <textarea id="idDenpyoNo" name="txtDenpyoNo" cols="8" rows="3" style="display:none;text-align: right;ime-mode: disabled;width:100px;"></textarea>
                        <input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >

                        <input type="text" id="idDenpyoNo_From" name="txtDenpyoNo_From" maxlength="8" style="text-align: right;ime-mode: disabled;width:100px;vertical-align: middle;">
		            </div>

		            <div style="vertical-align: top;" class="left">
			            &nbsp;～&nbsp;
                        <input type="text" id="idDenpyoNo_To" name="txtDenpyoNo_To" maxlength="8" style="text-align: right;ime-mode: disabled;width:100px;vertical-align: middle;">
		            </div>

		            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>"  value="<%= P_CON_DENPYO_VALUE %>" checked><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>" >値指定</label>
		            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>" value="<%= P_CON_DENPYO_VALUES %>"       ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>">複数指定</label>
		            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>"  value="<%= P_CON_DENPYO_RANGE %>"    	  ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>" >範囲指定</label>
                </td>
                <td width="22%" align="center">
			        <img src="<%= G_CON_IMG_BTN_DENPYO_DISP %>" alt="伝票表示" class="img_button img_left" style="vertical-align: top;" name="imgCmdDenpyo" id="imgCmdDenpyo"/>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <!--発注書兼納品書No. -->
    <% If apintSoftoMerit_UseFlg = 1 Then %>
    <tr>
        <td class="cell_header" nowrap>
	        発注書兼納品書No.
        </td>
        <td class="cell_field" nowrap>
            <table>
            <tr>
                <td>
		            <div style="width:235px;" class="left">
		                <textarea id="idHacchushoKenNohinshoNo" name="txtHacchushoKenNohinshoNo" cols="8" rows="3" style="display:none;text-align: right;ime-mode: disabled;width:110px;"></textarea>
                        <input type="text" id="idHacchushoKenNohinshoNo_From" name="txtHacchushoKenNohinshoNo_From" maxlength="12" style="text-align: right;ime-mode: disabled;width:110px;vertical-align: middle;">
		            </div>
		            <input type="radio" name="rdoHacchushoKenNohinshoNo" id="rdoHacchushoKenNohinshoNo_<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE %>"  value="<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE %>" checked><label for="rdoHacchushoKenNohinshoNo_<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE %>" >値指定</label>
		            <input type="radio" name="rdoHacchushoKenNohinshoNo" id="rdoHacchushoKenNohinshoNo_<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>" value="<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>"       ><label for="rdoHacchushoKenNohinshoNo_<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>">複数指定</label>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <% End If %>
    <!--摘要(摘要フラグがONの時のみ表示) -->
    <%If apintTekiyoFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            摘要
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>"  value="<%=P_CON_TEKIYO_ALL %>" checked><label for="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>" >全て</label>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"   value="<%=P_CON_TEKIYO_ON %>"         ><label for="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"  >有</label>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>"  value="<%=P_CON_TEKIYO_OFF %>"        ><label for="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>" >無</label>
            </td>
        </tr>
    <%End If %>
    <!--備考(備考フラグがONの時orソフメリフラグがONの時表示) -->
    <%If apintBikoFlg = 1 Or apintSoftoMerit_UseFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            備考
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ALL %>"  value="<%=P_CON_BIKO_ALL %>" checked><label for="rdoBiko_<%=P_CON_BIKO_ALL %>" >全て</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ON %>"   value="<%=P_CON_BIKO_ON %>"         ><label for="rdoBiko_<%=P_CON_BIKO_ON %>"  >有</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_OFF %>"  value="<%=P_CON_BIKO_OFF %>"        ><label for="rdoBiko_<%=P_CON_BIKO_OFF %>" >無</label>
		        <span style="margin-left:15px;"></span>
                <input type="text" id="txtBiko" name="txtBiko" style="width:225px;">
                <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>"  value="<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>" checked><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>" >部分一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>" value="<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>"       ><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>">完全一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>"  value="<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>"><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>" >前方一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>" value="<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>"       ><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>">後方一致</label>
            </td>
        </tr>
    <%End If %>
    <!--発注差異 -->
    <tr>
        <td class="cell_header" nowrap>
	        発注差異
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ALL %>"  value="<%=P_CON_HACCHU_ALL %>" checked><label for="rdoHacchu_<%=P_CON_HACCHU_ALL %>" >全て</label>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ON %>"   value="<%=P_CON_HACCHU_ON %>"         ><label for="rdoHacchu_<%=P_CON_HACCHU_ON %>"  >有</label>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_OFF %>"  value="<%=P_CON_HACCHU_OFF %>"        ><label for="rdoHacchu_<%=P_CON_HACCHU_OFF %>" >無</label>
        </td>
    </tr>
    <!--伝票起票 -->
    <tr>
        <td class="cell_header" nowrap>
	        伝票起票
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"      value="<%=P_CON_DENPYO_ALL %>" checked><label for="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"    >全て</label>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_HACCHU %>"   value="<%=P_CON_DENPYO_HACCHU %>"     ><label for="rdoDenpyo_<%=P_CON_DENPYO_HACCHU %>" >発注伝票</label>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"    value="<%=P_CON_DENPYO_SINKI %>"      ><label for="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"  >新規起票伝票</label>
        </td>
    </tr>

	</table>
	
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"         name="Select_Common_LogonKigyoCd"	   value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">

    <%'ザーログイン時のみ %>
    <%If apintFcMode = G_CON_FC_MODE_SER Then %>
        <input type="hidden" id="idBumonSelector_IdKigyoSelect"         value="idKigyoSelector">
        <input type="hidden" id="idTenpoSelector_IdKigyoSelect"         value="idKigyoSelector">
		<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" 	value="idKigyoSelector">
    <%End If %>
    <%'店舗ログイン時以外のみ %>
    <%If apstrWkComType <> CON_TENPO Then %>
        <input type="hidden" id="idBumonSelector_IdTenpoSelect"         value="idTenpoSelector">
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" 	value="idTenpoSelector">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
	<%Else %>
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
    <%End If %>
    
    <%'検索条件の非表示フラグ %>
	<input type="hidden" id="hidKingakuFlg"     value="<%= apintKingakuFlg %>">
	<input type="hidden" id="hidTekiyoFlg"      value="<%= apintTekiyoFlg %>">
	<input type="hidden" id="hidBikoFlg"        value="<%= apintBikoFlg %>">
    <input type="hidden" id="hidSoftoMeritUseFlg"   value="<%= apintSoftoMerit_UseFlg %>">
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
<div id="divMeisai" style="height:auto; width:auto;">
</div>

<div id="divDenpyo" style="height:auto; width:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
