<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  配送ﾊﾟﾀｰﾝの集約をラジオボタンにする by 内田
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	Dim xIdx
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xInitCheck

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:850px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="17%">
		<col width="*">
	</colgroup>
	<!--表示条件 -->
	<tr>
		<td class="cell_header">
			表示条件
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoJyoken" id="rdoJyoken_<%=P_CON_JYOKEN_TENPO %>"    value="<%=P_CON_JYOKEN_TENPO%>" checked onclick="afOnClickRdoDisp(this.value);"><label for="rdoJyoken_<%=P_CON_JYOKEN_TENPO%>"  >店舗別</label>
			<input type="radio" name="rdoJyoken" id="rdoJyoken_<%=P_CON_JYOKEN_SHOKUZAI %>" value="<%=P_CON_JYOKEN_SHOKUZAI%>"      onclick="afOnClickRdoDisp(this.value);"><label for="rdoJyoken_<%=P_CON_JYOKEN_SHOKUZAI%>"  >食材別</label>
			<input type="radio" name="rdoJyoken" id="rdoJyoken_<%=P_CON_JYOKEN_BUNRUI %>"   value="<%=P_CON_JYOKEN_BUNRUI%>"        onclick="afOnClickRdoDisp(this.value);"><label for="rdoJyoken_<%=P_CON_JYOKEN_BUNRUI%>"  >分類別</label>
		</td>
	</tr>
	<!--出力区分 -->
	<tr>
		<td class="cell_header">
			出力区分
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoOutPutKbn" id="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_KIGYO%>"    value="<%=P_CON_OUTPUTKBN_KIGYO%>"           ><label for="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_KIGYO%>"  >企業単位</label>
			<input type="radio" name="rdoOutPutKbn" id="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_TENPO%>"    value="<%=P_CON_OUTPUTKBN_TENPO%>"           ><label for="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_TENPO%>"  >店舗単位</label>
			<input type="radio" name="rdoOutPutKbn" id="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_KIGYOALL%>" value="<%=P_CON_OUTPUTKBN_KIGYOALL%>" checked><label for="rdoOutPutKbn_<%=P_CON_OUTPUTKBN_KIGYOALL%>"  >全企業</label>
		</td>
	</tr>
	<!--日付指定 -->
	<tr>
		<td class="cell_header">
			日付指定
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"   value="<%=P_CON_HIDUKE_NOHINBI%>" checked onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"  ><%=apstrLblNouhinbiDate %>指定</label>
			<input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_HACCHUBI%>"  value="<%=P_CON_HIDUKE_HACCHUBI%>"        onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_HACCHUBI%>" >発注日指定</label>
		    <input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>" value="<%=P_CON_HIDUKE_PICKINGBI%>"       onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>">ﾋﾟｯｷﾝｸﾞ日指定</label>
		</td>
	</tr>
	<!--指定日 -->
	<tr>
		<td class="cell_header">
			<label id="idLblNouhinbi"><%=apstrLblNouhinbiDate %></label>
		</td>
		<td class="cell_field">
		    <!--指定日FROM -->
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
			<font id="idYoubiFrom"></font>&nbsp;
			<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
				onclick="asSetCalenderTitle('idSelYearFrom','idSelMonthFrom','idSelDayFrom',afGetYoubiFrom,'<%= Cint(xYear) - 1 %>','<%= Cint(xYear) + 1%>',10,100,'FROM');">
		    &nbsp;&nbsp;～&nbsp;&nbsp;
		    <!--指定日TO -->
			<% '--- 年 %>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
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
			<font id="idYoubiTo"></font>&nbsp;
			<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
				onclick="asSetCalenderTitle('idSelYearTo','idSelMonthTo','idSelDayTo',afGetYoubiTo,'<%= Cint(xYear) - 1 %>','<%= Cint(xYear) + 1%>',10,100,'TO');">
		</td>
	</tr>
    <!--企業名称 -->
    <tr>
	    <td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
		    企業名称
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
	        <input type="hidden" id="idKigyoSelector_ExcludeUnavailable" value="1">
   </td>
    </tr>
    <!--ロケーション -->
    <tr>
	    <td class="cell_header" rowspan="2">
		    ロケーション
	    </td>
	    <td class="cell_field" style="padding:3px;">
		    <select id="idLocationSelector" name="selLocation" class="sel_MeisaiTenpo">
            <%Call csMakeList(apstrLocationList, 0, 1, Null, False, apintLocationListCnt) %>
		    </select>
	    </td>
    </tr>
    <tr>
	    <td class="cell_field">
			<input type="radio" name="rdoLocation" id="rdoLocation_<%=P_CON_LOCATION_OFF%>"     value="<%=P_CON_LOCATION_OFF%>" checked><label for="rdoLocation_<%=P_CON_LOCATION_OFF%>"  >非表示</label>
			<input type="radio" name="rdoLocation" id="rdoLocation_<%=P_CON_LOCATION_HEADER%>"  value="<%=P_CON_LOCATION_HEADER%>"     ><label for="rdoLocation_<%=P_CON_LOCATION_HEADER%>" >表示(ヘッダ)</label>
			<input type="radio" name="rdoLocation" id="rdoLocation_<%=P_CON_LOCATION_MEISAI%>"  value="<%=P_CON_LOCATION_MEISAI%>"     ><label for="rdoLocation_<%=P_CON_LOCATION_MEISAI%>">表示(明細)</label>
	    </td>
    </tr>
    <!--配送パタ－ン -->
	<tr>
	    <td class="cell_header">
		    配送パタ－ン
	    </td>
	    <td class="cell_field" style="padding: 3px;">
	        <table style="width:100%;">
	        <tr>
	            <td style="width:280px;">
		            <select id="idHaisoPatternSelector" name="selHaisoPattern" style="width:250px;">
		            </select>
                    <input type="hidden" id="idHaisoPatternSelector_InitValue"     value="<% = -999 %>">
                    <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"  value="<% = 2 %>">
                    <input type="hidden" id="idHaisoPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
                    <input type="hidden" id="idHaisoPatternSelector_IdKigyoSelect" value="idKigyoSelector">
                    <input type="hidden" id="idHaisoPatternSelector_CouplingType"  value="<% = G_CON_COUPLING_TYPE_SINGLE_FORM_ONLY %>">
                    <input type="hidden" id="idHaisoPatternSelector_SpecialValueType"   value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
                    <input type="hidden" id="idHaisoPatternSelector_ReferHacchuControl" value="1">
                </td>
                <td>
	                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF %>"    value="<%=P_CON_PAGE_BREAK_OFF%>" checked onclick="afHaisoPatternDisable(this.value);"><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF%>"  >配送パターンごとに改ページしない</label> <br />
	                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON %>"     value="<%=P_CON_PAGE_BREAK_ON%>"          onclick="afHaisoPatternDisable(this.value);"><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON%>"  >配送パターンごとに改ページする</label>
                </td>
            </tr>
            </table>
	    </td>
    </tr>

    <!--表示単位 -->
    <tr>
	    <td class="cell_header">
		    表示単位
	    </td>
	    <td class="cell_field">
			<input type="radio" name="rdoTani" id="rdoTani_<%=P_CON_TANI_TANKA%>"   value="<%=P_CON_TANI_TANKA%>" checked><label for="rdoTani_<%=P_CON_LOCATION_OFF%>"  >単価単位</label>
			<input type="radio" name="rdoTani" id="rdoTani_<%=P_CON_TANI_HACCHU%>"  value="<%=P_CON_TANI_HACCHU%>"       ><label for="rdoTani_<%=P_CON_LOCATION_HEADER%>" >発注単位</label>
	    </td>
    </tr>
	</table>
	
	<table width="100%">
		<tr>
			<td>
				※企業選択時は帳票には企業計は表示されません。 
			</td>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="img1"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"    name="Select_Common_LogonShiiresakiCd"  value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_MstReferType"         name="Common_MstReferType"			   value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"  name="Common_FlagMaintenanceOnly"	   value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">


	<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">		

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
<div id="divMeisai" style="height:auto; width:850px;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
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
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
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
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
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
