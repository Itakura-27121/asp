<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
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
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:850px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="*">
	</colgroup>
	<!--表示パターン -->
	<tr>
		<td class="cell_header2">
			表示パターン
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_HAISOSHIME %>"   value="<%=P_CON_KENSAKU_HAISOSHIME%>" checked><label for="rdoKensaku_<%=P_CON_KENSAKU_HAISOSHIME%>"  >配送・締情報</label>
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_HAISO %>"   value="<%=P_CON_KENSAKU_HAISO%>"        ><label for="rdoKensaku_<%=P_CON_KENSAKU_HAISO%>"  >配送情報</label>
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_SHIME %>"   value="<%=P_CON_KENSAKU_SHIME%>"        ><label for="rdoKensaku_<%=P_CON_KENSAKU_SHIME%>"  >締情報</label>
		</td>
	</tr>
	<!--対象期間 -->
	<tr>
		<td class="cell_header2">
			対象期間
		</td>
		<td class="cell_field">
			<span id="id_DateFrom" style>
				<% '--- 年 %>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
                    <input type="text" id="idSelYearFrom" name="selYearFrom" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubiFrom();" style="vertical-align: middle;">
				<%Else %>
				    <select id="idSelYearFrom" name="selYearFrom"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubiFrom()">
				        <% Call csMakeNumberListStep(xYear, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
				    </select>
				<%End If %>
				年
				<% '--- 月 %>
				<select id="idSelMonthFrom" name="selMonthFrom" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubiFrom()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				月
				<% '--- 日 %>
				<select id="idSelDayFrom" name="selDayFrom" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubiFrom()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				日
				<% '--- 曜日、カレンダ %>
				<span id="idYoubiFrom"></span>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','対象期間','',afGetYoubiFrom,'<%= Cint(xYear)%>','<%= Cint(xYear) + 1%>',10,100);">
			    &nbsp;&nbsp;～31日間
			</span>
		</td>
	</tr>
	<%If apstrWkComType = CON_SIIRE Then    '仕入先ログイン%>
	    <!--企業名 -->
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
			    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
		    </td>
	    </tr>
	    <!--店舗名 -->
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="" />
		    </td>
		    <td class="cell_field" style=" height:85px;padding: 3px;">
			    <select id="idTenpoSelector" name="selTenpo" size="5" multiple style="width:99%;">
			    </select>
			    <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
			    <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
			    <input type="hidden" id="idTenpoSelector_IdKigyoSelect"    value="idKigyoSelector">
		    </td>
	    </tr>
	<%ElseIf apstrWkComType = CON_TENPO Then        '店舗ログイン%>
	        <!--仕入先名 -->
	        <tr>
		        <td class="cell_header2" nowrap>
			        仕入先名
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_MeisaiTenpo">
			        </select>
			        <input type="hidden" id="idShiiresakiSelector_InitValue"        value="<% = 0 %>">
			        <input type="hidden" id="idShiiresakiSelector_FlagNoSelect"     value="1">
			        <input type="hidden" id="idShiiresakiSelector_ValueType"        value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
		        </td>
	        </tr>
	<%Else      '仕入先ログイン以外%>
	    <%Select Case apintFcMode %>
	    <%Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR    '企業ログイン、SVRログイン%>
	        <!--店舗名 -->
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
			        <input type="hidden" id="idTenpoSelector_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
		        </td>
	        </tr>
	        <!--仕入先名 -->
	        <tr>
		        <td class="cell_header2" nowrap>
			        仕入先名
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_MeisaiTenpo">
			        </select>
			        <input type="hidden" id="idShiiresakiSelector_InitValue"        value="<% = 0 %>">
			        <input type="hidden" id="idShiiresakiSelector_FlagNoSelect"     value="1">
			        <input type="hidden" id="idShiiresakiSelector_ValueType"        value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			        <input type="hidden" id="idShiiresakiSelector_IdTenpoSelect"    value="idTenpoSelector">
		        </td>
	        </tr>
	        <!--表示単位 -->
	        <tr>
		        <td class="cell_header2" nowrap>
			        表示単位
		        </td>
		        <td class="cell_field" nowrap>
			        <input type="radio" name="rdoHyojiTani" id="rdoHyojiTani_<%=P_CON_KENSAKU_TENPO_TANI %>"        value="<%=P_CON_KENSAKU_TENPO_TANI %>" checked><label for="rdoHyojiTani_<%=P_CON_KENSAKU_TENPO_TANI %>"  >店舗単位</label>
			        <input type="radio" name="rdoHyojiTani" id="rdoHyojiTani_<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"   value="<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"   ><label for="rdoHyojiTani_<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"  >仕入先単位</label>
		        </td>
	        </tr>
	    <%Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER    'FCｼﾞｰログイン、FCｻﾞｰログイン%>
	        <!--企業名 -->
	        <tr>
		        <td class="cell_header2" nowrap>
		            <%If apintFcMode = G_CON_FC_MODE_SEE Then %>
			            企業名（R）
		            <%Else %>
		                企業名（E）
		            <%End If %>
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
			        </select>
			        <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			        <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
		        </td>
	        </tr>
	        <!--店舗名 -->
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
			        <input type="hidden" id="idTenpoSelector_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
			        <input type="hidden" id="idTenpoSelector_IdKigyoSelect"    value="idKigyoSelector">
		        </td>
	        </tr>
	        <!--仕入先名 -->
	        <tr>
		        <td class="cell_header2" nowrap>
			        仕入先名
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_MeisaiTenpo">
			        </select>
			        <input type="hidden" id="idShiiresakiSelector_InitValue"        value="<% = 0 %>">
			        <input type="hidden" id="idShiiresakiSelector_FlagNoSelect"     value="1">
			        <input type="hidden" id="idShiiresakiSelector_ValueType"        value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			        <input type="hidden" id="idShiiresakiSelector_IdKigyoSelect"    value="idKigyoSelector">
			        <input type="hidden" id="idShiiresakiSelector_IdTenpoSelect"    value="idTenpoSelector">
		        </td>
	        </tr>
	        <!--表示単位 -->
	        <tr>
		        <td class="cell_header2" nowrap>
			        表示単位
		        </td>
		        <td class="cell_field" nowrap>
			        <input type="radio" name="rdoHyojiTani" id="rdoHyojiTani_<%=P_CON_KENSAKU_TENPO_TANI %>"        value="<%=P_CON_KENSAKU_TENPO_TANI %>" checked><label for="rdoHyojiTani_<%=P_CON_KENSAKU_TENPO_TANI %>"  >店舗単位</label>
			        <input type="radio" name="rdoHyojiTani" id="rdoHyojiTani_<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"   value="<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"   ><label for="rdoHyojiTani_<%=P_CON_KENSAKU_SHIIRESAKI_TANI %>"  >仕入先単位</label>
		        </td>
	        </tr>
	    <%End Select %>
    <%End If %>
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
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"    name="Select_Common_LogonShiiresakiCd"  value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"         name="Select_Common_LogonKigyoCd"	   value="<%= aplngLogonKigyoCd %>">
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
<div id="divMeisai" style="height:auto; width:1250px;">
</div>

<%
'--------------------------------------------------
' 明細部(PDF出力時ﾛｰﾄﾞ用)
'--------------------------------------------------
%>
<div id="divMeisaiForPDF" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
If apstrWkComType = CON_SIIRE Then
'仕入先ログイン
    '企業検索レイヤー用
    Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
Else
'仕入先ログイン以外
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(False)
End If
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
