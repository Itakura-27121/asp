<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
<div class="global-main">


<div id="divKensaku" name="divKensaku">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="*">
	</colgroup>
	<!--表示件数 -->
	<tr>
		<td colspan="2" align="center" class="cell_searchtitle">
			検索条件
		</td>
	</tr>
	<tr>
	    <td class="cell_header">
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
                    <input type="text" id="idSelYear_From" name="selYear_From" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi_From();" style="width:75px;">
				<%Else %>
				    <select id="idSelYear_From" name="selYear_From"  style="WIDTH: 75px" onchange="afGetYoubi_From()">
				        <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
				    </select>
				<%End If %>
				年
				<% '--- 月 %>
				<select id="idSelMonth_From" name="selMonth_From" style="WIDTH: 60px" onchange="afGetYoubi_From()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				月
				<% '--- 日 %>
				<select id="idSelDay_From" name="selDay_From" style="WIDTH: 60px" onchange="afGetYoubi_From()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				日
				<% '--- 曜日、カレンダ %>
				<font id="idYoubi_From"></font>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender"
					onclick="csSetCalender('idSelYear_From','idSelMonth_From','idSelDay_From','仕入日From','',afGetYoubi_From,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>');">
			        &nbsp;&nbsp;～
			</div>
    	    <!--仕入日(To) -->
			<div id="idKikanArea_T" class="left">
				<% '--- 年 %>
				<% If Trim(CStr(Session("ComType"))) = 1 Then %>
                    <input type="text" id="idSelYear_To" name="selYear_To" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi_To();" style="width:75px;">
				<%Else %>
				    <select id="idSelYear_To" name="selYear_To"  style="WIDTH: 75px" onchange="afGetYoubi_To()">
				        <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
				    </select>
				<%End If %>
				年
				<% '--- 月 %>
				<select id="idSelMonth_To" name="selMonth_To" style="WIDTH: 60px" onchange="afGetYoubi_To()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				月
				<% '--- 日 %>
				<select id="idSelDay_To" name="selDay_To" style="WIDTH: 60px" onchange="afGetYoubi_To()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				日
				<% '--- 曜日、カレンダ %>
				<font id="idYoubi_To"></font>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" id="imgCalendarOn" valign="middle" class="point imgCalender"
					onclick="csSetCalender('idSelYear_To','idSelMonth_To','idSelDay_To','仕入日To','',afGetYoubi_To,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>');">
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
			    <select id="idKigyoSelector" name="selKigyo" style="width:100%;">
			    </select>
	            <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
	            <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
		    </td>
	    </tr>
	<%End If %>
    <!--店舗名-->
	<%If apstrWkComType <> CON_TENPO Then %>
        <!--店舗ログイン時以外-->
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpener" style="cursor:pointer;" nowrap>
	            店舗名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idTenpoSelector" name="selTenpo" style="width:100%;">
	            </select>
	            <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            </td>
        </tr>
    <%Else %>
        <!--店舗ログイン時以外-->
        <tr>
            <td class="cell_header" nowrap>
                店舗名
            </td>
            <td class="cell_field">
                <%=Session("wk_BrcName")%>
            </td>
        </tr>
    <%End If %>
    <!--部門名 -->
    <tr>
	    <td class="cell_header nowrap">
		    部門名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idBumonSelector" name="selBumon" style="width:100%;">
		    </select>
		    <input type="hidden" id="idBumonSelector_InitValue"       value="<% = 0 %>">
		    <input type="hidden" id="idBumonSelector_ValueType"       value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
	    </td>
    </tr>
    <!--仕入先名 -->
    <tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" style="cursor:pointer;" nowrap>
		    仕入先名
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" style="width:100%;">
			</select>
		    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
        </td>
    </tr>
    <!--配送パターン名 -->
    <tr>
	    <td class="cell_header nowrap">
		    配送ﾊﾟﾀｰﾝ名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idHaisouPatternSelector" name="selHaisouPattern" style="width:100%;">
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
	            <br />
	            <input type="radio" name="rdoKingaku" id="rdoKingaku_<%=P_CON_KINGAKU_TENPO %>"   value="<%=P_CON_KINGAKU_TENPO %>"        ><label for="rdoKingaku_<%=P_CON_KINGAKU_TENPO %>"  >店舗仕入金額</label>
            </td>
        </tr>
    <%End If %>
    <!--伝票番号 -->
	<tr>
		<td class="cell_header">
	        伝票番号
            <span id="imgCmdDenpyo" name="imgCmdDenpyo" class="img_button">
                <br />
                <img src="<%= G_CON_IMG_BTN_DENPYO_DISP_S %>" style="width:90px;height:auto;cursor:pointer;">
			</span>
		</td>
        <td class="cell_field">
            <span style="width:150px;">
	            <textarea id="idDenpyoNo" name="txtDenpyoNo" cols="8" rows="3" style="display:none;text-align: right;ime-mode: disabled;width:70px;"></textarea>
                <input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >

                <input type="text" id="idDenpyoNo_From" name="txtDenpyoNo_From" class="txtNum8" maxlength="8" style="vertical-align: middle;">
            </span>

            <span style="vertical-align: top;">
		        &nbsp;～&nbsp;
                <input type="text" id="idDenpyoNo_To" name="txtDenpyoNo_To" class="txtNum8" maxlength="8" style="vertical-align: top;">
	        </span>
	        <br />
            <span style="vertical-align: top;">
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>"  value="<%= P_CON_DENPYO_VALUE %>" checked><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>" >値指定</label>
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>" value="<%= P_CON_DENPYO_VALUES %>"       ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>">複数指定</label>
	            <br />
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>"  value="<%= P_CON_DENPYO_RANGE %>"    	  ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>" >範囲指定</label>
            </span>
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
	        <br />
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"    value="<%=P_CON_DENPYO_SINKI %>"      ><label for="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"  >新規起票伝票</label>
        </td>
    </tr>
    <!--検索/クリアボタン-->
    <tr>
		<td colspan="4" align="right" class="cell_searchtitle" style="padding:5 5 5 5;">

			<table align="right">
			<tr>
				<td align="right">
					<table width="95px" class="tblResetBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_RESET %>"></td>
						<td>クリア</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="95px" class="tblSearchBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_SEARCH %>" style="width:auto;height:auto;"></td>
						<td>検 索</td>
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
    <input type="hidden" id="hidShinkiBtnFlg"   value="<%= apintShinkiBtnFlg %>">
</form>
</div>



<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message_SmartPhone
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; width:100%;">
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
Call csCreateTenpoSearchLayerHtml_NoFrame_Param(False)
Call csCreateShiiresakiSearchLayerHtml_NoFrame_Param_TSF040(False)

'***** common_t用背景div *****
Call csCommonDivHtml_NoFrame()
%>
</div>
<%
End Sub

Sub asCreateHtml_Common_Message_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message_Tablet() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 
'*  備考        :
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:100%; height:200px; vertical-align:middle; text-align:center;"></div>
</div>
<%
End Sub
%>
