<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.16 共通セレクトボックスのリスト表示に必要な、営業所CDのhidden値を設定 by 末永
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:660px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        
        <tr>
            
            <td class="cell_header" width="140px">
                表示件数
            </td>
            <td class="cell_field" width="500px">
                <select id="lngDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>

        </tr>
        <% If apblnIsShiire Then %>
            <tr>
                <td class="cell_header" rowspan="2">
                        納品日
                </td>
                <td class="cell_field" colspan="3">
                    <div id="idNouhinDayShitei" class="left">

                        <label for="lngNouhinDayShitei_<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>">
                            <input type="radio" name="lngNouhinDayShitei"
                                id="lngNouhinDayShitei_<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>"
                                value="<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>"
                                <% cwStr(cfCompareToChecked(aplngNouhinDayShitei, P_CON_DATE_SHITEI_SINGLE)) %>
                                onchange="asChangeNouhinDayShitei()"/>単日指定
                        </label>
                        <label for="lngNouhinDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>">
                            <input type="radio" name="lngNouhinDayShitei"
                                id="lngNouhinDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                                value="<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                                <% cwStr(cfCompareToChecked(aplngNouhinDayShitei, P_CON_DATE_SHITEI_MULTIPLE)) %>
                                onchange="asChangeNouhinDayShitei()"/>範囲指定
                        </label>
                    </div>
                </td>
            </tr>
            <tr>
                <td class="cell_field" colspan="3">
                    <% If apblnIsAspit Then%>
                        <input type="text" id="dateNouhinDayDateFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateNouhinDayDateFrom)%>">
                    <%Else%>
                        <select id="dateNouhinDayDateFrom_Y" aspitdate="true">
                            <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinDayDateFrom), NULL) %>
                        </select>
                    <%End If %>年
                    <select id="dateNouhinDayDateFrom_M" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinDayDateFrom), NULL) %>
                    </select><span id="lbldateNouhinDayDateFrom_M">月</span>
                    <select id="dateNouhinDayDateFrom_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinDayDateFrom), NULL) %>
                    </select><span id="lbldateNouhinDayDateFrom_D">日</span>
                    <span id="dateNouhinDayDateFrom_W"></span>
                    <img id="imgNouhinDayDateFrom_Calender" name="imgNouhinDayDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　           ～　
                    <% If apblnIsAspit Then%>
                        <input type="text" id="dateNouhinDayDateTo_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateNouhinDayDateTo)%>">
                    <%Else%>
                    <select id="dateNouhinDayDateTo_Y" aspitdate="true" class="txtDisabled">
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinDayDateTo), NULL) %>
                    </select>
                    <%End If %>年
                    <select id="dateNouhinDayDateTo_M" aspitdate="true class="txtDisabled">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinDayDateTo), NULL) %>
                    </select><span id="lbldateNouhinDayDateTo_M">月</span>
                    <select id="dateNouhinDayDateTo_D" aspitdate="true" class="txtDisabled">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinDayDateTo), NULL) %>
                    </select><span id="lbldateNouhinDayDateTo_D">日</span>
                    <span id="dateNouhinDayDateTo_W"></span>
                    <img id="imgNouhinDayDateTo_Calender" name="imgNouhinDayDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender" alt="カレンダー" title="カレンダーを表示します" />
                </td>
            </tr>
        <% Else %>
            <tr>
                <td class="cell_header" rowspan="2">
                        仕入日
                </td>
                <td class="cell_field" colspan="3">
                    <div id="idShiireDayShitei" class="left">

                        <label for="lngShiireDayShitei_<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>">
                            <input type="radio" name="lngShiireDayShitei"
                                id="lngShiireDayShitei_<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>"
                                value="<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>"
                                <% cwStr(cfCompareToChecked(aplngShiireDayShitei, P_CON_DATE_SHITEI_SINGLE)) %>
                                onchange="asChangeShiireDayShitei()"/>単日指定
                        </label>
                        <label for="lngShiireDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>">
                            <input type="radio" name="lngShiireDayShitei"
                                id="lngShiireDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                                value="<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                                <% cwStr(cfCompareToChecked(aplngShiireDayShitei, P_CON_DATE_SHITEI_MULTIPLE)) %>
                                onchange="asChangeShiireDayShitei()"/>範囲指定
                        </label>
                    </div>
                </td>
            </tr>
            <tr>
                <td class="cell_field" colspan="3">
                    <% If apblnIsAspit Then%>
                        <input type="text" id="dateShiireDayDateFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateShiireDayDateFrom)%>">
                    <%Else%>
                        <select id="dateShiireDayDateFrom_Y" aspitdate="true">
                            <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiireDayDateFrom), NULL) %>
                        </select>
                    <%End If %>年
                    <select id="dateShiireDayDateFrom_M" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiireDayDateFrom), NULL) %>
                    </select><span id="lbldateShiireDayDateFrom_M">月</span>
                    <select id="dateShiireDayDateFrom_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateShiireDayDateFrom), NULL) %>
                    </select><span id="lbldateShiireDayDateFrom_D">日</span>
                    <span id="dateShiireDayDateFrom_W"></span>
                    <img id="imgShiireDayDateFrom_Calender" name="imgShiireDayDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　           ～　
                    <% If apblnIsAspit Then%>
                        <input type="text" id="dateShiireDayDateTo_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateShiireDayDateTo)%>">
                    <%Else%>
                    <select id="dateShiireDayDateTo_Y" aspitdate="true" class="txtDisabled">
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiireDayDateTo), True) %>
                    </select>
                    <%End If %>年
                    <select id="dateShiireDayDateTo_M" aspitdate="true class="txtDisabled">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiireDayDateTo), True) %>
                    </select><span id="lbldateShiireDayDateTo_M">月</span>
                    <select id="dateShiireDayDateTo_D" aspitdate="true" class="txtDisabled">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateShiireDayDateTo), True) %>
                    </select><span id="lbldateShiireDayDateTo_D">日</span>
                    <span id="dateShiireDayDateTo_W"></span>
                    <img id="imgShiireDayDateTo_Calender" name="imgShiireDayDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender" alt="カレンダー" title="カレンダーを表示します" />
                </td>
            </tr>
        <% End If %>
        <% If apblnEigyoshoResultFlg Then %>
            <tr>
                <td class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki">
                    営業所名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" colspan="3">
                    <select id="idEigyoshoSelector" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="idEigyoshoSelector_9999AllAnd0None"  value="1">
                </td>
            </tr>
        <%End If %>
        <% If apblnIsShiire Then %>
            <tr>
                <td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" width="120px">
                    企業名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" colspan="3">
                    <select id="idKigyoSelector" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"    value="0">
                    <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect" value="1">
                    <input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"    value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
        			<input type="hidden" aspitignore="true" id="idKigyoSelector_IdEigyoshoSelect"  value="idEigyoshoSelector">
                </td>
            </tr>
            <tr>
                <td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" width="120px">
                    店舗名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" colspan="3">
                    <select id="idTenpoSelector" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"     value="0">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="2">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"     value="<% cwStr(G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO) %>">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
        			<input type="hidden" aspitignore="true" id="idTenpoSelector_IdEigyoshoSelect"  value="idEigyoshoSelector">
                </td>
            </tr>
        
        <% Else %>
            <% If Not apblnIsTenpo Then %>
                <tr>
                    <td class="cell_header_search TenpoSearchAreaOpenerSecond">
                        店舗名
                        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                        <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
                        <input type="hidden" class="LayerTop"  value="" />
                        <input type="hidden" class="LayerLeft" value="350" />
                    </td>
                    <td class="cell_field" style="padding: 3px;" colspan="3">
                        <select id="lngTenpo" class="sel_100per">
                        </select>
                        <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
                        <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
                        <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                    </td>
                </tr>
            <% End If %>

            <tr>
                <td class="cell_header_search ShiiresakiSearchAreaOpenerSecond">
                    仕入先
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngShiiresaki" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;">
                    <select id="lngShiiresaki" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_InitValue"        value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagNoSelect"     value="1">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ValueType"        value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_IdKigyoSelect"    value="lngKigyo">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_IdTenpoSelect"    value="intTenpo">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagKeepSelected" value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagRefineOnlyKigyo"      value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ExcludeAutoKenpinKubun"   value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ReferTorihikiSetting"     value="0">
                </td>
            </tr>
        <% End If %>
        <tr>
            <td class="cell_header">
                発注書兼納品書No.
            </td>
            <td class="cell_field" colspan="3">
                <div id="idHachuNouhinNoText" class="left">
                    <input type="text" id="strHachuNouhinNoFrom" class="txtAlphabet txtNum12" maxlength="12"
                     value="<% cwStr(apstrHachuNouhinNoFrom) %>" />
                </div>
                <div id="idHachuNouhinNoTextArea" class="left nodisp">
                    <textarea id="strHachuNouhinNo" class="txtCode" style="width:110px;"><% cwStr(apstrHachuNouhinNo) %></textarea>
                    <input type="hidden" id="strHachuNouhinNoTemp" />
                </div>
                <div id="idHachuNouhinNoShiteiMethod" class="left">
                    <label for="lngHachuNouhinNoShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngHachuNouhinNoShiteiMethod"
                         id="lngHachuNouhinNoShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngHachuNouhinNoMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngHachuNouhinNoShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngHachuNouhinNoShiteiMethod"
                         id="lngHachuNouhinNoShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngHachuNouhinNoMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                         />複数指定
                    </label>
                </div>
            </td>
        </tr>

        <tr>
            <td class="cell_header">
                備考
            </td>
            <td class="cell_field" colspan="3">
                <div id="idBikouText" class="left">
                    <input type="text" id="strBikouFrom" class="txtAlphabet txtNum12" maxlength="12"
                     value="<% cwStr(apstrBikouFrom) %>" />
                </div>
                <div id="idBikouShiteiMethod" class="left">
                    <label for="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>">
                        <input type="radio" name="lngBikouShiteiMethod"
                         id="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                         value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngBikouMethod, G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)) %>
                         />部分一致
                    </label>
                    <label for="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>">
                        <input type="radio" name="lngBikouShiteiMethod"
                         id="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                         value="<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                         <% cwStr(cfCompareToChecked(aplngBikouMethod, G_CON_NAME_SHITEI_METHOD_EXACT_MATCH)) %>
                         />完全一致
                    </label>
                    <label for="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>">
                        <input type="radio" name="lngBikouShiteiMethod"
                         id="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                         value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                         <% cwStr(cfCompareToChecked(aplngBikouMethod, G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH)) %>
                         />前方一致
                    </label>
                    <label for="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>">
                        <input type="radio" name="lngBikouShiteiMethod"
                         id="lngBikouShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                         value="<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                         <% cwStr(cfCompareToChecked(aplngBikouMethod, G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH)) %>
                         />後方一致
                    </label>
                </div>
            </td>
        </tr>
        
        <tr>
            <td class="cell_header" rowspan="2">
                控えの出力
            </td>
            <td class="cell_field" colspan="3">
                <div id="idHikaeOutput" class="left">

                    <label for="lngHikaeOutput_<% cwStr(P_CON_HIKAE_OUTPUT_ON) %>">
                        <input type="radio" name="lngHikaeOutput"
                            id="lngHikaeOutput_<% cwStr(P_CON_HIKAE_OUTPUT_ON) %>"
                            value="<% cwStr(P_CON_HIKAE_OUTPUT_ON) %>"
                            <% cwStr(cfCompareToChecked(aplngHikaeOutput, P_CON_HIKAE_OUTPUT_ON)) %>
                            "/>有り
                    </label>
                    <label for="lngHikaeOutput_<% cwStr(P_CON_HIKAE_OUTPUT_OFF) %>">
                        <input type="radio" name="lngHikaeOutput"
                            id="lngHikaeOutput_<% cwStr(P_CON_HIKAE_OUTPUT_OFF) %>"
                            value="<% cwStr(P_CON_HIKAE_OUTPUT_OFF) %>"
                            <% cwStr(cfCompareToChecked(aplngHikaeOutput, P_CON_HIKAE_OUTPUT_OFF)) %>
                            />無し
                    </label>
                </div>
            </td>
        </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    <input type="hidden" id="blnEigyoshoResultFlg"      value="<%= cfIIf(apblnEigyoshoResultFlg, 1, 0) %>" />

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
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
    

If apblnIsShiire Then
    '営業所検索レイヤー用
    Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(True)
    '企業検索レイヤー用
    Call asCreateKigyoSearchLayerHtml_Shiiresaki(True)
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Shiiresaki(True)
Else
    '仕入先検索レイヤー用
    Call csCreateShiiresakiSearchLayerHtml_Param(True)
    If Not(apblnIsTenpo) Then
        '店舗検索レイヤー用
        Call csCreateTenpoSearchLayerHtml_Param(True)
    End If
End If


End Sub

%>
