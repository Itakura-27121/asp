<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xIdx
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xRowDisplay

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)
    '日付指定行の表示判定
    If apintSubHF_UseFlg = 1 Then
        'ﾋﾟｯｷﾝｸﾞ日に設定がある場合のみ表示
        xRowDisplay = ""
    Else
        xRowDisplay = "none"
    End If
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:900px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<!--表示件数 -->
	<tr>
	    <td width="17%" class="cell_header">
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
	<!--日付指定 -->
    <tr style="display:<%=xRowDisplay%>;">
		<td class="cell_header">
<!--			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'divKomokuHidukeShitei')">日付指定</span> -->
			日付指定
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"       value="<%=P_CON_HIDUKE_NOHINBI%>" checked onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"     ><%=apstrLblNouhinbiDate %>指定</label>
		    <input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>"     value="<%=P_CON_HIDUKE_PICKINGBI%>"       onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>"   >ﾋﾟｯｷﾝｸﾞ日指定</label>
		</td>
	</tr>
	<!--指定日 -->
	<tr>
		<td class="cell_header" rowspan="2">
			<label id="idLblNouhinbi"><%=apstrLblNouhinbiDate %></label>
		</td>
		<td class="cell_field">
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_SINGLE %>"  value="<%=P_CON_KIKAN_SINGLE %>"       ><label for="rdoKikan_<%=P_CON_KIKAN_SINGLE %>">単日指定</label>
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_RANGE %>"   value="<%=P_CON_KIKAN_RANGE %>" checked><label for="rdoKikan_<%=P_CON_KIKAN_RANGE %>" >範囲指定</label>
		</td>
	</tr>
    <tr>
		<td class="cell_field">
		    <!--指定日FROM -->
			<div id="idKikanArea_F" class="left">
			    <% '--- 年 %>
			    <% if Trim(CStr(Session("ComType"))) = 1 then %>
                    <input type="text" id="idSelYearFrom" name="selYearFrom" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubiFrom();" style="vertical-align: middle;">
			    <%Else %>
			        <select id="idSelYearFrom" name="selYearFrom"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubiFrom()">
			            <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
			        </select>
			    <%End If %>
			    年
			    <% '--- 月 %>
			    <select id="idSelMonthFrom" name="selMonthFrom" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubiFrom()">
				    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
			    </select>
			    月
			    <% '--- 日 %>
			    <select id="idSelDayFrom" name="selDayFrom" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubiFrom()">
				    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
			    </select>
			    日
			    <% '--- 曜日、カレンダ %>
			    <span id="idYoubiFrom"></span>&nbsp;
			    <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
				    onclick="asSetCalenderTitle('idSelYearFrom','idSelMonthFrom','idSelDayFrom','From',afGetYoubiFrom,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
            </div>
    	    <!--仕入日TO -->
			<div id="idKikanArea_T" class="left">
		        &nbsp;&nbsp;～&nbsp;&nbsp;
			    <% '--- 年 %>
			    <% If Trim(CStr(Session("ComType"))) = 1 Then %>
                    <input type="text" id="idSelYearTo" name="selYearTo" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubiTo();" style="vertical-align: middle;">
			    <%Else %>
			        <select id="idSelYearTo" name="selYearTo"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubiTo()">
			            <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
			        </select>
			    <%End If %>
			    年
			    <% '--- 月 %>
			    <select id="idSelMonthTo" name="selMonthTo" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubiTo()">
				    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
			    </select>
			    月
			    <% '--- 日 %>
			    <select id="idSelDayTo" name="selDayTo" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubiTo()">
				    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
			    </select>
			    日
			    <% '--- 曜日、カレンダ %>
			    <span id="idYoubiTo"></span>&nbsp;
			    <img src="<%=G_CON_IMG_CALENDER%>" id="imgCalendarOn" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
				    onclick="asSetCalenderTitle('idSelYearTo','idSelMonthTo','idSelDayTo','To',afGetYoubiTo,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
		        <img src="<%=G_CON_IMG_CALENDER_DIS %>" id="imgCalendarOff" valign="middle" class="imgCalender" />
            </div>
		</td>
	</tr>
    <!--企業名称 -->
    <tr>
	    <td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
		    企業名
		    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		    <input type="hidden" class="LayerTop" value="" />
		    <input type="hidden" class="LayerLeft" value="" />
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
		    </select>
		    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
		    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
	    </td>
    </tr>
    <!--店舗名称 -->
    <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki">
		    店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
	    </td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
    </tr>
    <!--科目名称 -->
    <tr>
	    <td class="cell_header">
		    科目名
	    </td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idKamokuSelector" name="selTenpo" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idKamokuSelector_NoSelectLabelType"  value="0">
			<input type="hidden" id="idKamokuSelector_ValueType"     value="<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"  value="0">
			<input type="hidden" id="idKamokuSelector_CostKubun"     value="<% = apstrCostKbn %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"   value="0">
			<input type="hidden" id="idKamokuSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
    </tr>
    <!--配送パタ－ン -->
		<tr>
	    <td class="cell_header">
		    配送パタ－ン名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idHaisoPatternSelector" name="selHaisoPattern" style="width:250px;">
		    </select>
            <input type="hidden" id="idHaisoPatternSelector_InitValue"     value="<% = -999 %>">
            <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"  value="<% = 2 %>">
            <input type="hidden" id="idHaisoPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idHaisoPatternSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idHaisoPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
            <input type="hidden" id="idHaisoPatternSelector_ReferHacchuControl" value="1" />
	    </td>
    </tr>
    <!--伝票番号 -->
    <tr>
        <td class="cell_header" rowspan="2" nowrap>
	        伝票番号
        </td>
		<td class="cell_field">
            <input type="radio" name="rdoDenpyoType" id="rdoDenpyoType_<%=P_CON_DENPYO_KIGYO %>"        value="<%=P_CON_DENPYO_KIGYO %>" checked ><label for="rdoDenpyoType_<%=P_CON_DENPYO_KIGYO %>">企業</label>
            <input type="radio" name="rdoDenpyoType" id="rdoDenpyoType_<%=P_CON_DENPYO_SHIIRESAKI %>"   value="<%=P_CON_DENPYO_SHIIRESAKI %>"    ><label for="rdoDenpyoType_<%=P_CON_DENPYO_SHIIRESAKI %>" >仕入先</label>
		</td>
	</tr>
    <tr>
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
                <td width="22%">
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
    <!--マスタ単価差異 -->
    <tr>
        <td class="cell_header" nowrap>
	        マスタ単価差異
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_ON %>"   value="<%=P_CON_TANKASAI_ON %>"         ><label for="rdoTankaSai_<%=P_CON_TANKASAI_ON %>"  >差異有</label>
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_OFF %>"  value="<%=P_CON_TANKASAI_OFF %>"        ><label for="rdoTankaSai_<%=P_CON_TANKASAI_OFF %>" >差異無</label>
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_ALL %>"  value="<%=P_CON_TANKASAI_ALL %>" checked><label for="rdoTankaSai_<%=P_CON_TANKASAI_ALL %>" >全て</label>
        </td>
    </tr>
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
    <!--備考(備考フラグがONの時のみ表示) -->
    <%If apintBikoFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            備考
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ALL %>"  value="<%=P_CON_BIKO_ALL %>" checked><label for="rdoBiko_<%=P_CON_BIKO_ALL %>" >全て</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ON %>"   value="<%=P_CON_BIKO_ON %>"         ><label for="rdoBiko_<%=P_CON_BIKO_ON %>"  >有</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_OFF %>"  value="<%=P_CON_BIKO_OFF %>"        ><label for="rdoBiko_<%=P_CON_BIKO_OFF %>" >無</label>
		        <span style="margin-left:15px;"></span>
                <input type="text" id="txtBiko" name="txtBiko" style="width:270px;">
                <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>"  value="<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>" checked><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH %>" >部分一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>" value="<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>"       ><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_EXACT_MATCH %>">完全一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>"  value="<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>"><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH %>" >前方一致</label>
		        <input type="radio" name="rdoBikoShiteiMethod" id="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>" value="<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>"       ><label for="rdoBikoShiteiMethod_<%= G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH %>">後方一致</label>
            </td>
        </tr>
    <%End If %>
    <!--発注区分対象(発注区分対象フラグがONの時のみ表示)-->
    <%If apintHacchuKbnFlg = 1 Then %>
    <tr>
        <td class="cell_header" nowrap>
            発注区分対象
        </td>
        <td class="cell_field" nowrap>
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>"  value="<%=P_CON_HATTYU_KBN_ALL %>" checked><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>" >全て</label>
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"   value="<%=P_CON_HATTYU_KBN_NORMAL %>"         ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"  >通常発注分</label>
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>"  value="<%=P_CON_HATTYU_KBN_ADD %>"        ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>" >通常締後の追加発注分のみ</label>
        </td>
    </tr>
    <%End If %>
	</table>
	
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="img1"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"    name="Select_Common_LogonShiiresakiCd"  value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"      name="Select_Common_LogonEigyoshoCd"    value="<%= aplngEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= Left(apstrSysDate, 10) %>">
	<input type="hidden" id="idSelect_Common_MstReferType"         name="Common_MstReferType"			   value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"  name="Common_FlagMaintenanceOnly"	   value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">


    <%'検索条件の非表示フラグ %>
	<input type="hidden" id="hidTekiyoFlg"      value="<%= apintTekiyoFlg %>">
	<input type="hidden" id="hidBikoFlg"        value="<%= apintBikoFlg %>">
	<input type="hidden" id="hidHacchuKbnFlg"        value="<%= apintHacchuKbnFlg %>">
	<input type="hidden" id="hidPickingbiFlg"   value="<%= apintSubHF_UseFlg %>">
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
<div id="divMeisai" style="height:auto;">
</div>

<div id="divDenpyo" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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
