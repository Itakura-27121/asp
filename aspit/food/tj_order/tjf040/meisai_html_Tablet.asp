<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Tablet()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.12.2  発注区分対象追加対応 by 藤本
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'************************************************************************
	Dim xIdx
	Dim xIdx2
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay
    Dim xHtmlArray()

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)

	'*** HTML配列化(項目の有無が複雑なため) ***
	xIdx = -1
	If apintTekiyoFlg = 1 Then
	'摘要
		xIdx = xIdx + 1
		Redim Preserve xHtmlArray(1,xIdx)
		xHtmlArray(0,xIdx) = "摘要"
		xHtmlArray(1,xIdx) = "<input type='radio' name='rdoTekiyo' id='rdoTekiyo_" & P_CON_TEKIYO_ALL & "' value='" & P_CON_TEKIYO_ALL & "'checked><label for='rdoTekiyo_" & P_CON_TEKIYO_ALL & "' >全て</label>"
		xHtmlArray(1,xIdx) = xHtmlArray(1,xIdx) + "<input type='radio' name='rdoTekiyo' id='rdoTekiyo_" & P_CON_TEKIYO_ON & "' value='" & P_CON_TEKIYO_ON & "'><label for='rdoTekiyo_" & P_CON_TEKIYO_ON & "' >有</label>"
		xHtmlArray(1,xIdx) = xHtmlArray(1,xIdx) + "<input type='radio' name='rdoTekiyo' id='rdoTekiyo_" & P_CON_TEKIYO_OFF & "' value='" & P_CON_TEKIYO_OFF & "'><label for='rdoTekiyo_" & P_CON_TEKIYO_OFF & "' >無</label>"
	End If

	If apintBikoFlg = 1 Then
	'備考
		xIdx = xIdx + 1
		Redim Preserve xHtmlArray(1,xIdx)
		xHtmlArray(0,xIdx) = "備考"
		xHtmlArray(1,xIdx) = "<input type='radio' name='rdoBiko' id='rdoBiko_" & P_CON_BIKO_ALL & "'  value='" & P_CON_BIKO_ALL & "' checked><label for='rdoBiko_" & P_CON_BIKO_ALL & "' >全て</label>"
		xHtmlArray(1,xIdx) = xHtmlArray(1,xIdx) + "<input type='radio' name='rdoBiko' id='rdoBiko_" & P_CON_BIKO_ON & "'  value='" & P_CON_BIKO_ON & "' ><label for='rdoBiko_" & P_CON_BIKO_ON & "' >有</label>"
		xHtmlArray(1,xIdx) = xHtmlArray(1,xIdx) + "<input type='radio' name='rdoBiko' id='rdoBiko_" & P_CON_BIKO_OFF & "'  value='" & P_CON_BIKO_OFF & "' ><label for='rdoBiko_" & P_CON_BIKO_OFF & "' >無</label>"
	End If
%>

<div class="global-main">
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" name="divKensaku">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="13%">
		<col width="32%">
		<col width="13%">
		<col width="32%">
	</colgroup>
	<tr>
		<td colspan="4" align="center" class="cell_searchtitle">
			検索条件
		</td>
	</tr>
	<tr>
    	<!--表示件数 -->
	    <td class="cell_header">
		    表示件数
	    </td>
	    <td class="cell_field" colspan="3">
		    <select id="idSelKensu" name="selKensu" style="width:80px;">
		    <%
		    For xIdx2 = 5 To 25 Step 5 
		    %>
			    <option value="<%= xIdx2 %>"><%= xIdx2 %></option>
		    <%
		    Next
		    %>
			    <option value="50"	>50</option>
			    <option value="100"	>100</option>
		    </select>&nbsp;件
	    </td>
	</tr>
	<tr>
        <!--日付指定 -->
        <td class="cell_header">
	        日付指定
        </td>
        <td class="cell_field" colspan="3">
		    <input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_SHITEINASHI%>"   value="<%=P_CON_HIDUKE_SHITEINASHI%>"checked onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_SHITEINASHI%>" >指定無し</label>
			<input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_JUCHUBI%>"       value="<%=P_CON_HIDUKE_JUCHUBI%>"            onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_JUCHUBI%>"     >受注日指定</label>
			<input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"       value="<%=P_CON_HIDUKE_NOHINBI%>"            onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_NOHINBI%>"     ><%=apstrLblNouhinbiDate %>指定</label>
			<%If apintSubHF_UseFlg = 1 Then%>
			    <input type="radio" name="rdoHiduke" id="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>" value="<%=P_CON_HIDUKE_PICKINGBI%>"          onclick="afOnClickRdoHiduke(this.value);"><label for="rdoHiduke_<%=P_CON_HIDUKE_PICKINGBI%>"   >ﾋﾟｯｷﾝｸﾞ日指定</label>
		    <%End If%>
        </td>
	</tr>
    <tr>
        <!--指定日 -->
        <td class="cell_header">
	        <label id="idLblNouhinbi"><%=apstrLblNouhinbiDate %></label>
        </td>
		<td class="cell_field" colspan="3">
	        <div id="idHidukeArea" style>
		        <% '--- 年 %>
		        <% if Trim(CStr(Session("ComType"))) = 1 then %>
                    <input type="text" id="idSelYearFrom" name="selYearFrom" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubiFrom();" style="vertical-align: middle;">
		        <%Else %>
		            <select id="idSelYearFrom" name="selYearFrom" style="WIDTH: 75px" onchange="afGetYoubiFrom()">
		                <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
		            </select>
		        <%End If %>
		        年
		        <% '--- 月 %>
		        <select id="idSelMonthFrom" name="selMonthFrom" style="WIDTH: 60px" onchange="afGetYoubiFrom()">
			        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
		        </select>
		        月
		        <% '--- 日 %>
		        <select id="idSelDayFrom" name="selDayFrom" style="WIDTH: 60px" onchange="afGetYoubiFrom()">
			        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
		        </select>
		        日
		        <% '--- 曜日、カレンダ %>
		        <font id="idYoubiFrom"></font>&nbsp;
		        <img src="<%=G_CON_IMG_CALENDER%>" id="imgCalendarOn" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
			        onclick="asSetCalenderTitle('idSelYearFrom','idSelMonthFrom','idSelDayFrom',afGetYoubiFrom,'<%= Cint(xYear) - 1 %>','<%= Cint(xYear) + 1%>',10,100);">
			    <img src="<%=G_CON_IMG_CALENDER_DIS %>" id="imgCalendarOff" valign="middle" class="imgCalender" />
	        </div>
		</td>
	</tr>
    <tr>
        <!--企業名称-->
        <td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
            企業名
            <img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TJ)%>" width="60px" height="30px">
            <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
            <input type="hidden" class="LayerTop" value="60" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" colspan="3" nowrap>
            <select id="idKigyoSelector" name="selKigyo" style="width:100%;">
            </select>
		    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
		    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
            <input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO)%>">
        </td>
	</tr>
    <tr>
        <!--店舗名称 -->
		<td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
		    店舗名
	  		<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TJ)%>" width="60px" height="30px">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop"  value="60" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" colspan="3" nowrap>
			<select id="idTenpoSelector" name="selTenpo" style="width:100%;">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idTenpoSelector_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO)%>">
        </td>
    </tr>
    <!--科目名称 -->
    <tr>
	    <td class="cell_header" nowrap>
		    科目名
	    </td>
	    <td class="cell_field" colspan="3">
		    <select id="idKamokuSelector" name="selKamoku" style="width:100%;">
		    </select>
			<input type="hidden" id="idKamokuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idKamokuSelector_NoSelectLabelType"  value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KAMOKU)%>">
			<input type="hidden" id="idKamokuSelector_ValueType"     value="<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"  value="0">
			<input type="hidden" id="idKamokuSelector_CostKubun"     value="<% = apstrCostKbn %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"   value="0">
			<input type="hidden" id="idKamokuSelector_IdKigyoSelect" value="idKigyoSelector">
	    </td>
    </tr>
    <!--配送パターン名 -->
    <tr>
	    <td class="cell_header" nowrap>
		    配送パターン名
	    </td>
	    <td class="cell_field" colspan="3">
		    <select id="idHaisoPatternSelector" name="selHaisoPattern" style="width:100%;">
		    </select>
            <input type="hidden" id="idHaisoPatternSelector_InitValue"     value="<% = -999 %>">
            <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"  value="<% = 2 %>">
            <input type="hidden" id="idHaisoPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idHaisoPatternSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idHaisoPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
            <input type="hidden" id="idHaisoPatternSelector_ReferHacchuControl" value="1" />
            <input type="hidden" id="idHaisoPatternSelector_SpecialValueLabelType"  value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN)%>">
	    </td>
    </tr>
    <tr>
	    <td class="cell_header" nowrap>
		    伝票番号
	    </td>
        <td class="cell_field" colspan="3" nowrap>
            <table style="width:95%;">
	        <colgroup>
		        <col width="78%">
		        <col width="*">
	        </colgroup>
            <tr>
            <td>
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
		    <td>
		        <div style="width:130px;">
                    <img src="<%= G_CON_IMG_BTN_DENPYO_DISP %>" class="img_button" name="imgCmdDenpyo" id="imgCmdDenpyo" style="width:auto;height:auto;">
				</div>
		    </td>
            </tr>
            </table>
        </td>
    </tr>
	<tr>
        <!--マスタ単価差異 -->
        <td class="cell_header">
	        マスタ単価差異
        </td>
        <td class="cell_field" colspan="3">
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_ON %>"   value="<%=P_CON_TANKASAI_ON %>"         ><label for="rdoTankaSai_<%=P_CON_TANKASAI_ON %>"  >差異有</label>
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_OFF %>"  value="<%=P_CON_TANKASAI_OFF %>"        ><label for="rdoTankaSai_<%=P_CON_TANKASAI_OFF %>" >差異無</label>
	        <input type="radio" name="rdoTankaSai" id="rdoTankaSai_<%=P_CON_TANKASAI_ALL %>"  value="<%=P_CON_TANKASAI_ALL %>" checked><label for="rdoTankaSai_<%=P_CON_TANKASAI_ALL %>" >全て</label>
        </td>
	</tr>
    <tr>
    
	<%'摘要～備考
	If xIdx >= 0 Then
	    For xIdx = 0 To Ubound(xHtmlArray,2)
            If xIdx Mod 2 = 0 Then%>
            <!--表示が左側-->
			    <%If xIdx = Ubound(xHtmlArray,2) Then%>
                <!--最後の項目(一列分の幅)-->
	                <tr>
	                    <td class="cell_header" width="15%">
				            <%=xHtmlArray(0,xIdx)%>
	                    </td>
	                    <td class="cell_field" width="85%" colspan="3">
				            <%=xHtmlArray(1,xIdx)%>
	                    </td>
	                </tr>
			    <%Else%>
	                <tr>
	                    <td class="cell_header">
				            <%=xHtmlArray(0,xIdx)%>
	                    </td>
	                    <td class="cell_field">
				            <%=xHtmlArray(1,xIdx)%>
	                    </td>
	            <%End If%>
	        <%Else%>
            <!--表示が右側-->
                    <td class="cell_header">
	                    <%=xHtmlArray(0,xIdx)%>
                    </td>
                    <td class="cell_field">
	                    <%=xHtmlArray(1,xIdx)%>
                    </td>
                </tr>
		    <%End If
	    Next
	End If%>
	
    <!--発注区分対象(発注区分対象フラグがONの時のみ表示)-->
    <%If apintHacchuKbnFlg = 1 Then %>
    <tr>
        <td class="cell_header">
            発注区分対象
        </td>
        <td class="cell_field" colspan="3">
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>"  value="<%=P_CON_HATTYU_KBN_ALL %>" checked><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>" >全て</label>
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"   value="<%=P_CON_HATTYU_KBN_NORMAL %>"         ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"  >通常発注分</label>
            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>"  value="<%=P_CON_HATTYU_KBN_ADD %>"        ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>" >通常締後の追加発注分のみ</label>
        </td>
    </tr>
    <%End If %>
    <!--締済伝票表示区分 -->
    <tr>
        <td class="cell_header" nowrap>
            締済伝票表示区分
        </td>
        <td class="cell_field" nowrap colspan="3">
	        <input type="radio" name="rdoShimeZumiHyojiKbn" id="rdoShimeZumiHyojiKbn_<%cwStr(P_CON_SHIME_ZUMI_DISPLAY)%>" value ="<%cwStr(P_CON_SHIME_ZUMI_DISPLAY)%>" ><label for="rdoShimeZumiHyojiKbn_<%cwStr(P_CON_SHIME_ZUMI_DISPLAY)%>">表示する</label>
	        <input type="radio" name="rdoShimeZumiHyojiKbn" id="rdoShimeZumiHyojiKbn_<%cwStr(P_CON_SHIME_ZUMI_HIDE)%>" value="<%cwStr(P_CON_SHIME_ZUMI_HIDE)%>" checked><label for="rdoShimeZumiHyojiKbn_<%cwStr(P_CON_SHIME_ZUMI_HIDE)%>">表示しない</label>
        </td>
    </tr>

    <!--検索/クリアボタン-->
    <tr>
		<td colspan="4" align="right" class="cell_searchtitle" style="padding:5 5 5 5;">

			<table align="right">
			<tr>
				<td align="right">
					<table width="100px" class="tblResetBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_RESET %>"></td>
						<td>クリア</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100px" class="tblSearchBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_SEARCH %>" style="width:auto;height:auto;"></td>
						<td>検　索</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
			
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
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message_Tablet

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
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)

'***** common_t用背景div *****
Call csCommonDivHtml()
%>

</div>

<%
End Sub

Sub asCreateHtml_Common_Message_Tablet()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message_Tablet() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:50px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:100%; height:200px; vertical-align:middle; text-align:center;"></div>
</div>
<%
End Sub

%>
