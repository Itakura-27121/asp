<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <%If Not apstrWkComType = CON_SIIRE Then %>
    <tr>
        <td class="common_search_cell_header" width="100px">
            出力対象
        </td>
        <td class="cell_field" width="*">
            <label for="blnDisplayBeforeHacchuJime">
                <input type="checkbox" id="blnDisplayBeforeHacchuJime" value="1" <% cwStr(cfIIf(apblnDisplayBeforeHacchuJime, "checked", "")) %> />
                発注締前のデータも表示する
            </label>
        </td>
    </tr>
    <%End If %>
    <tr>
        <td class="common_search_cell_header" width="120px">
            納品日
        </td>
        <td class="cell_field" colspan="3">
            <%If apstrComType = CON_ASPIT Then %>
            <input type="text" id="NouhinDay_Y" class="txtNum4" value="<%cwStr(cfYear(apNouhinDay)) %>" maxlength="4" style="vertical-align: middle;">年
            <%Else %>
            <select id="NouhinDay_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apNouhinDay), Null) %>
            </select>年
            <%End If %>
            <select id="NouhinDay_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apNouhinDay), Null) %>
            </select>月
            <select id="NouhinDay_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apNouhinDay), Null) %>
            </select>日
            <span id="NouhinDay_W">　</span>
            <img name="imgNouhinDay_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <%If apstrWkComType = CON_SIIRE Then %>

    <tr>
        <td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" width="120px">
            企業名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;width:40px;height:20px;">
            <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="idKigyoSelector" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"           value="0">
            <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"        value="1">
            <input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"           value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="idKigyoSelector_NoSelectLabelType"   value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;width:40px;height:20px;">
            <input type="hidden" class="Id_SelectBox" value="strTenpoCd" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="strTenpoCd" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="strTenpoCd_InitValue"           value="0">
            <input type="hidden" aspitignore="true" id="strTenpoCd_FlagNoSelect"        value="1">
            <input type="hidden" aspitignore="true" id="strTenpoCd_ValueType"           value="<% cwStr(G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO) %>">
            <input type="hidden" aspitignore="true" id="strTenpoCd_IdKigyoSelect"       value="idKigyoSelector">
            <input type="hidden" aspitignore="true" id="strTenpoCd_NoSelectLabelType"   value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
        </td>
    </tr>
        
    <%Else%>
        <% If Not apblnIsTenpo Then %>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
                店舗名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;width:40px;height:20px;">
                <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <select id="lngTenpo" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect"     value="lngKigyo">
            </td>
        </tr>
        <% End If %>
        <!--部門名 -->
        <tr>
	        <td class="common_search_cell_header nowrap">
		        部門名
	        </td>
	        <td class="cell_field" style="padding: 3px;" colspan="3">
		        <select id="idBumonSelector" class="sel_100per">
		        </select>
		        <input type="hidden" id="idBumonSelector_InitValue"         value="0">
		        <input type="hidden" id="idBumonSelector_ValueType"         value="<%cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
			    <input type="hidden" id="idBumonSelector_IdTenpoSelect"     value="lngTenpo">
                <input type="hidden" id="idBumonSelector_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON) %>">
	        </td>
        </tr>
        <!--仕入先名 -->
        <tr>
		    <td class="cell_header_search ShiiresakiSearchAreaOpenerSecond" nowrap>
		        仕入先名
	  		    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;width:40px;height:20px;">
			    <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			    <input type="hidden" class="LayerTop"  value="" />
			    <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
			    <select id="idShiiresakiSelector" class="sel_100per">
			    </select>
		        <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			    <input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			    <input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
			    <input type="hidden" id="idShiiresakiSelector_IdTenpoSelect"   value="lngTenpo">
                <input type="hidden" id="idShiiresakiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
            </td>
        </tr>
    <%End If %>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>

    <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
        <br /><br />
    <%End If %>

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <%If Not apstrWkComType = CON_SIIRE Then %>
        <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
        <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
        <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <%Else %>
        <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
        <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
        <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <%End If %>
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />

    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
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
' 共通部品用レイヤ
'--------------------------------------------------
    If Not apstrWkComType = CON_SIIRE Then
        If Not(apblnIsTenpo) Then
            '店舗検索レイヤー用
            Call csCreateTenpoSearchLayerHtml_Param(True)
        End If

        If apstrWkComType <> CON_SIIRE Then
            '仕入先検索レイヤー用
            Call csCreateShiiresakiSearchLayerHtml_Param(True)
        End If
    Else
        '企業検索レイヤー用
        Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)
        '店舗検索レイヤー用
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(True)
    End If

End Sub

%>
