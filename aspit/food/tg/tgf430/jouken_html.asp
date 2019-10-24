<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Jouken()
'*  機能概要    : 検索条件設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx
	'初期表示日
    Dim xYear	'年
    Dim xMonth	'月
    Dim xDay	'日

	xYear	= Year(apstrStartUpDateTime)
	xMonth	= Month(apstrStartUpDateTime)
    xDay	= Day(apstrStartUpDateTime)
    
    
%>

<%
'--------------------------------------------------
' Div⑥領域
'--------------------------------------------------
%>
<!-- 【tgf430】▼Div⑥検索条件設定画面▼<br> -->
<form name="frmFurikaeDenpyouKensakuJouken">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:900px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
		    <td class="cell_header" width="20%">
			    振替日
		    </td>
		    <td class="cell_field"  width="*" colspan="3">
			   <span>
			   
					<% '--- From年 %>
					<% '管理者の場合はテキストボックス%>
				    <% if Trim(CStr(Session("ComType"))) = 1 then %>
					    <input type="text" class="txtNum4" id="idSelKensakuYearFrom" name="selYearFrom" onchange="afGetKensakuYoubiFrom()" value='<%= xYear %>' maxlength="4">
					<%else%>
					    <select id="idSelKensakuYearFrom" name="selYearFrom" class="selNum5" onchange="afGetKensakuYoubiFrom()">
    					
						    <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
					    </select>
					    <input type="hidden" id="idSelKensakuResetYearFrom" name="selResetYearFrom" value="">
					<% end if %>
					年
					<% '--- From月 %>
					<select id="idSelKensakuMonthFrom" name="selMonthFrom" class="selNum3" onchange="afGetKensakuYoubiFrom()">
						<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelKensakuResetMonthFrom" name="selResetMonthFrom" value="">
					月
					<% '--- From日 %>
					<select id="idSelKensakuDayFrom" name="selDayFrom" class="selNum3" onchange="afGetKensakuYoubiFrom()">
						<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelKensakuResetDayFrom" name="selResetDayFrom" value="">
					日
					<% '--- From曜日、カレンダ %>
					<span id="idKensakuYoubiFrom"></span>&nbsp;
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point" alt="カレンダーを表示します"
						onclick="csSetCalender('idSelKensakuYearFrom','idSelKensakuMonthFrom','idSelKensakuDayFrom','振替日','',afGetKensakuYoubiFrom,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);" />
				</span>
				　～　
				<span>
					<% '--- To年 %>
					<% '管理者の場合はテキストボックス%>
				    <% if Trim(CStr(Session("ComType"))) = 1 then %>
					    <input type="text" class="txtNum4" id="idSelKensakuYearTo" name="selYearTo"  onchange="afGetKensakuYoubiTo()" value='<%= xYear %>' maxlength="4">
					<%else%>
					    <select id="idSelKensakuYearTo" name="selYearTo" class="selNum5" onchange="afGetKensakuYoubiTo()">
						    <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
					    </select>
					    <input type="hidden" id="idSelKensakuResetYearTo" name="selResetYearTo" value="">
					<% end if %>
					年
					<% '--- To月 %>
					<select id="idSelKensakuMonthTo" name="selMonthTo" class="selNum3" onchange="afGetKensakuYoubiTo()">
						<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelKensakuResetMonthTo" name="selResetMonthTo" value="">
					月
					<% '--- 開始日 %>
					<select id="idSelKensakuDayTo" name="selDayTo" class="selNum3" onchange="afGetKensakuYoubiTo()">
						<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelKensakuResetDayTo" name="selResetDayTo" value="">
					日
					<% '--- 曜日、カレンダ %>
					<span id="idKensakuYoubiTo"></span>&nbsp;
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point" alt="カレンダーを表示します"
						onclick="csSetCalender('idSelKensakuYearTo','idSelKensakuMonthTo','idSelKensakuDayTo','振替日','',afGetKensakuYoubiTo,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);" />
				</span>
				
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    備考
		    </td>
		    <td class="cell_field" colspan="3">
		        ＊&nbsp;<input type="text" id="idKensakuBikou" name="txtKensakuBikou" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    食材コード
		    </td>
		    <td class="cell_field">
			   <div style="width:150px;" class="left">
					<textarea name="txtShokuzaiCode" id="txtShokuzaiCode" rows="3" style="display:none;width:160px; ime-mode:disabled;"></textarea>
					<input type="text" name="txtShokuzaiCode_From" id="txtShokuzaiCode_From" value="" maxlength="13" style="width:160px; ime-mode:disabled;">
				</div>
				<div style="vertical-align: top;" class="left">
					&nbsp;&nbsp;&nbsp;&nbsp;<span>～</span>&nbsp;&nbsp;&nbsp;
					<input type="text" name="txtShokuzaiCode_To" id="txtShokuzaiCode_To" value="" maxlength="13" style="width:160px; ime-mode:disabled;">
				</div>
				
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    食材名称
		    </td>
		    <td class="cell_field">
			    ＊&nbsp;<input type="text" id="idShokuzaiNm" name="txtShokuzaiNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    メニューコード
		    </td>
		    <td class="cell_field">
			   <div style="width:150px;" class="left">
					<textarea name="txtMenuCode" id="txtMenuCode" rows="3" style="display:none; width:160px; ime-mode:disabled;" ></textarea>
					<input type="text" name="txtMenuCode_From" id="txtMenuCode_From" value="" maxlength="20" style="width:160px; ime-mode:disabled;">
				</div>
				<div style="vertical-align: top;" class="left">
					&nbsp;&nbsp;&nbsp;&nbsp;<span>～</span>&nbsp;&nbsp;&nbsp;
					<input type="text" name="txtMenuCode_To" id="txtMenuCode_To" value="" maxlength="20" style="width:160px; ime-mode:disabled;" >
				</div>
				
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    メニュー名称
		    </td>
		    <td class="cell_field">
			    ＊&nbsp;<input type="text" id="idMenuNm" name="txtMenuNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    伝票番号
		    </td>
		    <td class="cell_field">
			    <input type="text" name="DenpyouBangou" id="idDenpyouBangou" value="" maxlength="8" style="width:80px; ime-mode:disabled; text-align : right;">
		    </td>
	    </tr>
	</table>
	
	<br>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="float:left">
	    <tr>
		    <td class="cell_header" width="20%">
			    振替元科目
		    </td>
		    <td class="cell_field" width="30%">
			    <select id="idKensakuFurikaeMotoKamokuSelector" name="selKensakuFurikaemotoKamoku" style="width:95%;">
			    </select>
			    <input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_InitValue"     value="">
				<input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_DisplayGyomuKubun"  value="0">
				<input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idKensakuFurikaeMotoKamokuSelector_SummaryKubun"  value="0">
		    </td>
		    <td class="cell_header" width="20%">
			    振替先科目
		    </td>
		    <td class="cell_field" width="30%">
    		    <select id="idKensakuFurikaeSakiKamokuSelector" name="selKensakuFurikaesakiKamoku" style="width:95%;">
			    </select>
			    <input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_InitValue"     value="">
				<input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_DisplayGyomuKubun"  value="0">
				<input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idKensakuFurikaeSakiKamokuSelector_SummaryKubun"  value="0">
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener">
			    振替元店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idKensakuFurikaeMotoTenpoSelector" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field">
			    <select id="idKensakuFurikaeMotoTenpoSelector" name="selKensakuFurikaemotoTenpo" style="width:95%;">
			    </select>
			    <input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_InitValue"             value="0">
				<input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_FlagNoSelect"          value="1">
				<input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_ValueType"             value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_IdKigyoSelect"         value="<% cwStr(aplngLogonKigyoCd) %>">
				<input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_HaisouFurikaeTenpoFlg" value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idKensakuFurikaeMotoTenpoSelector_LogonTenpoCd"          value="<% cwStr(apLogonTenpoCd) %>">
		    </td>
		    <td class="cell_header_search TenpoSearchAreaOpener">
			    振替先店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idKensakuFurikaeSakiTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field">
    		    <select id="idKensakuFurikaeSakiTenpoSelector" name="selKensakuFurikaesakiTenpo" style="width:95%;">
				</select>
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_InitValue"             value="0">
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_FlagNoSelect"          value="1">
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_ValueType"             value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_IdKigyoSelect"         value="<% cwStr(aplngLogonKigyoCd) %>">
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_HaisouFurikaeTenpoFlg" value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idKensakuFurikaeSakiTenpoSelector_LogonTenpoCd"          value="<% cwStr(apLogonTenpoCd) %>">
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    振替元部門
		    </td>
		    <td class="cell_field">
			    <select id="idKensakuFurikaeMotoBumonSelector" name="selKensakuFurikaemotoBumon" style="width:95%;">
			    </select>
			    <input type="hidden" id="idKensakuFurikaeMotoBumonSelector_InitValue"	      	  value="0">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_FlagNoSelect"	      value="1">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_EnableNoConfig"	      value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 0, 1) %>">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_ValueType"			  value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_IdTenpoSelect" 	  	  value="idKensakuFurikaeMotoTenpoSelector">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_BumonKitenDate"        value="<% cwStr(apstrZaikoShimeNextYMD) %>">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_HaisouFurikaeTenpoFlg" value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idKensakuFurikaeMotoBumonSelector_LogonTenpoCd"          value="<% cwStr(apLogonTenpoCd) %>">
		    </td>
		    <td class="cell_header">
			    振替先部門
		    </td>
		    <td class="cell_field">
    		    <select id="idKensakuFurikaeSakiBumonSelector" name="selKensakuFurikaesakiBumon" style="width:95%;">
				</select>
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_InitValue"			  value="0">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_FlagNoSelect"		  value="1">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_EnableNoConfig"	      value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 0, 1) %>">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_ValueType"			  value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_IdTenpoSelect"      	  value="idKensakuFurikaeSakiTenpoSelector">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_BumonKitenDate"        value="<% cwStr(apstrZaikoShimeNextYMD) %>">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_HaisouFurikaeTenpoFlg" value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idKensakuFurikaeSakiBumonSelector_LogonTenpoCd"          value="<% cwStr(apLogonTenpoCd) %>">
		    </td>
	    </tr>
	</table>

	<br>

	    </form>
        <br>

        <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="float:left;margin-top:20px;">
            <tr>
                <td class="cell_header" colspan="2" align="center">表示条件</td>
            </tr>
            <tr>
                <td class="cell_header" width="20%">表示件数</td>
                <td class="cell_field"  width="*">
                    <select id="idSelKensu" name="selKensu" class="selNum3">
				        <%
				        For xIdx = 5 To 25 Step 5 
				        %>
					        <option value="<%= xIdx %>" <%= cfCompareToSelected(xIdx, apintSelKensu) %>><%= xIdx %></option>
				        <%
				        Next
				        %>
					    <option value="50"	<%= cfCompareToSelected(50, apintSelKensu) %>>50</option>
					    <option value="100"	<%= cfCompareToSelected(100, apintSelKensu) %>>100</option>
				    </select>&nbsp;件
			    </td>
            </tr>
            <tr>
                <td class="cell_header">表示順</td>
                <td class="cell_field">
                    <input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_1" value="1" checked><label for="rdoHyoujijun_1">振替日、伝票番号、振替先科目</label>
				    <input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_2" value="2"><label for="rdoHyoujijun_2">伝票番号、振替日、振替先科目</label>
				    <input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_3" value="3"><label for="rdoHyoujijun_3">振替先科目、振替日、伝票番号</label>
			    </td>
            </tr>
        </table>
        	    <table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgJoukenReset" id="imgJoukenReset"/>
			</td>
		</tr>
	    </table>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<%'個別画面用hidden項目 %>
	<input type="hidden" id="idStartUpDateTime" value="<%= apstrStartUpDateTime %>" />
</div>

<br>
<!--【tgf430】▼Div⑦領域▼<br> -->
<div id="idKensakuKekka" class="tbl_radius tbl_shadow tbl_border" style="height:auto; width:1800px"></div>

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
<!--【tgf430】▼明細表示部DIV▼<br> -->
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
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
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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

