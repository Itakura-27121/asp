<!-- kensaku_html_pc.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku_pc()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku_pc()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する(PC版)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px">
        <col width="300px">
        <col width="120px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" colspan="1">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td class="cell_header">
            食材コード
        </td>
        <td class="cell_field" colspan="1">
            <label for="intShowShokuzaiCode_<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_SHOW) %>">
                <input type="radio" name="intShowShokuzaiCode"
                 id="intShowShokuzaiCode_<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_SHOW) %>"
                 value="<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_SHOW) %>"
                 <% cwStr(cfCompareToChecked(apintShowShokuzaiCode, P_CON_SHOW_SHOKUZAI_CODE_SHOW)) %>
                 />表示する
            </label>
            <label for="intShowShokuzaiCode_<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_HIDE) %>">
                <input type="radio" name="intShowShokuzaiCode"
                 id="intShowShokuzaiCode_<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_HIDE) %>"
                 value="<% cwStr(P_CON_SHOW_SHOKUZAI_CODE_HIDE) %>"
                 <% cwStr(cfCompareToChecked(apintShowShokuzaiCode, P_CON_SHOW_SHOKUZAI_CODE_HIDE)) %>
                 />表示しない
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示順
        </td>
        <td class="cell_field" colspan="3">
            <label for="intSortOrder_<% cwStr(P_CON_SORT_ORDER_HACCHU_BUNRUI) %>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<% cwStr(P_CON_SORT_ORDER_HACCHU_BUNRUI) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_HACCHU_BUNRUI) %>"
                 <% cwStr(cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_HACCHU_BUNRUI)) %>
                 />発注分類優先順位順
            </label>
            <label for="intSortOrder_<% cwStr(P_CON_SORT_ORDER_SHOKUZAI_CODE) %>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<% cwStr(P_CON_SORT_ORDER_SHOKUZAI_CODE) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_SHOKUZAI_CODE) %>"
                 <% cwStr(cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_SHOKUZAI_CODE)) %>
                 />食材コード順
            </label>
            <label for="intSortOrder_<% cwStr(P_CON_SORT_ORDER_DAI_CHU_BUNRUI) %>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<% cwStr(P_CON_SORT_ORDER_DAI_CHU_BUNRUI) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_DAI_CHU_BUNRUI) %>"
                 <% cwStr(cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_DAI_CHU_BUNRUI)) %>
                 />食材大分類/中分類順
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            棚卸実施日
        </td>
        <td class="cell_field" colspan="3">
            <span id="idNotUseTanaoroshiCalendar" class="<% cwStr(cfIIf(apobjZaikoCtl.blnShow_idNotUseTanaoroshiCalendar, "", "nodisp")) %>">
                <select id="dateTanaoroshiDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTanaoroshiDate), "") %>
                </select>年
                <select id="dateTanaoroshiDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTanaoroshiDate), "") %>
                </select>月
                <span id="idDateTanaoroshiDate" class="<% cwStr(cfIIf(apobjZaikoCtl.blnShow_idDateTanaoroshiDate, "", "nodisp")) %>">
                    <select id="dateTanaoroshiDate_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTanaoroshiDate), "") %>
                    </select>日
                    <span id="dateTanaoroshiDate_W">　</span>
                    <img id="imgTanaoroshiDate_Calender" name="imgTanaoroshiDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button"
                     alt="カレンダー" title="カレンダーを表示します"
                     /><img id="imgTanaoroshiDate_Calender_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
                    　
                    <label id="lblIsEndOfMonthTanaoroshi" for="blnIsEndOfMonthTanaoroshi" class="<% cwStr(cfIIf(apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi, "", "nodisp")) %>">
                        <input type="checkbox" id="blnIsEndOfMonthTanaoroshi" value="1" />
                        月末の棚卸入力を行う
                    </label>
                </span>
            </span>
            <span id="idUseTanaoroshiCalendar" class="<% cwStr(cfIIf(apobjZaikoCtl.blnShow_idUseTanaoroshiCalendar, "", "nodisp")) %>">
                <select id="dateTanaoroshiCalendarDate" style="width:150px;">
                </select>
                <div id="idTanaoroshiCalendar" style="display:inline; padding: 2px; cursor:pointer; border:1px solid #E46C0A; background-color: #FFC000">
                    <img id="imgTanaoroshiCalendar" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="imgCalender"
                     alt="棚卸カレンダー" title="棚卸カレンダーを表示します"
                     /><img id="imgTanaoroshiCalendar_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
                    棚卸カレンダー
                </div>
                　
                <label id="lblEnableZaikoShimeZumiDate" for="blnEnableZaikoShimeZumiDate">
                    <input type="checkbox" id="blnEnableZaikoShimeZumiDate" value="1" />
                    在庫締済み日を指定
                </label>
                <select id="dateZaikoShimeZumiDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, "", "") %>
                </select>年
                <select id="dateZaikoShimeZumiDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, "", "") %>
                </select>月
                <select id="dateZaikoShimeZumiDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, "", "") %>
                </select>日
                <span id="dateZaikoShimeZumiDate_W">　</span>
                <img id="imgZaikoShimeZumiDate_Calender" name="imgZaikoShimeZumiDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button"
                 alt="カレンダー" title="カレンダーを表示します"
                 /><img id="imgZaikoShimeZumiDate_Calender_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
            </span>
        </td>
    </tr>
    <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
    <tr>
        <td class="cell_header_search KigyoSearchAreaOpenerSecond">
            企業名（R）
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngKigyo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"         value="<% cwStr(aplngKigyo) %>">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect"      value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"         value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngKigyo_DataFilterKubun"   value="<% cwStr(G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL) %>">
        </td>
    </tr>
    <% End If %>
    <tr>
        <% If apblnIsTenpo Then %>
        <td class="cell_header">
            店舗名
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="<% cwStr(cfIIf(apblnExistBumon, 1, 3)) %>">
            <% cwStr(Session("wk_BrcName")) %>
        </td>
        <% Else %>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
        </td>
        <td id="idCellTenpo" class="cell_field" style="padding: 3px;" colspan="<% cwStr(cfIIf(apblnExistBumon, 1, 3)) %>">
            <select id="intTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo_InitValue"             value="<% cwStr(apintTenpo) %>">
            <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"          value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_ValueType"             value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="intTenpo_IdKigyoSelect"         value="lngKigyo">
        </td>
        <% End If %>
        <% If apblnExistBumon Then %>
        <td class="cell_header_search BumonSearchAreaOpenerSecond">
            部門名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intBumon" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="1">
            <select id="intBumon" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intBumon_InitValue"             value="<% cwStr(apintBumon) %>">
            <input type="hidden" aspitignore="true" id="intBumon_DisableAutoLinkage"    value="1">
            <input type="hidden" aspitignore="true" id="intBumon_FlagNoSelect"          value="<% cwStr(apobjZaikoCtl.intBumon_FlagNoSelect) %>">
            <input type="hidden" aspitignore="true" id="intBumon_ValueType"             value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intBumon_NoSelectLabelType"     value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_BLANK) %>">
            <input type="hidden" aspitignore="true" id="intBumon_EnableNoConfig"        value="<% cwStr(apobjZaikoCtl.intBumon_EnableNoConfig) %>">
            <input type="hidden" aspitignore="true" id="intBumon_OneDataAutoSelected"   value="<% cwStr(apobjZaikoCtl.intBumon_OneDataAutoSelected) %>">
            <input type="hidden" aspitignore="true" id="intBumon_BumonKitenDate"        value="<% cwStr(apstrBumonKitenDate) %>">
            <input type="hidden" aspitignore="true" id="intBumon_IdKigyoSelect"         value="lngKigyo">
            <input type="hidden" aspitignore="true" id="intBumon_IdTenpoSelect"         value="intTenpo">
        </td>
        <% End If %>
    </tr>
    </table>
    <input type="hidden" id="blnExistBumon" value="<% cwStr(cfIIf(apblnExistBumon, 1, 0)) %>">
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;">
    <colgroup>
        <col width="120px">
        <col width="300px">
        <col width="120px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            マスタ情報をもとにした絞込み条件
        </td>
    </tr>
    <tr>
        <td class="cell_header_search HacchuBunrui_tg_SearchAreaOpenerSecond">
            発注分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngHacchuBunrui" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngHacchuBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_InitValue"          value="<% cwStr(aplngHacchuBunrui) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_DisableAutoLinkage" value="1">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_FlagNoSelect"       value="<% cwStr(afGetHacchuBunrui_FlagNoSelect()) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableNotIncluded"  value="<% cwStr(afGetHacchuBunrui_EnableNotIncluded()) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableIncludedAny"  value="<% cwStr(afGetHacchuBunrui_EnableIncludedAny()) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdKigyoSelect"      value="lngKigyo">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdTenpoSelect"      value="intTenpo">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdBumonSelect"      value="<% cwStr(cfIIf(apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1, "intBumon", "")) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateFrom"        value="<% cwStr(apdateHacchuBunruiUseDateFrom) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateTo"          value="<% cwStr(apdateHacchuBunruiUseDateTo) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search DaiBunruiSearchAreaOpenerSecond">
            食材大分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intDaiBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="1">
            <select id="intDaiBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intDaiBunrui_InitValue"     value="<% cwStr(apintSyokuzaiDaiBunrui) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_IdKigyoSelect" value="lngKigyo">
        </td>
        <td class="cell_header_search ChuBunruiSearchAreaOpenerSecond">
            食材中分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intChuBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="1">
            <select id="intChuBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intChuBunrui_InitValue"     value="<% cwStr(apintSyokuzaiChuBunrui) %>">
            <input type="hidden" aspitignore="true" id="intChuBunrui_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="intChuBunrui_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI) %>">
            <input type="hidden" aspitignore="true" id="intChuBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdKigyoSelect" value="lngKigyo">
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdDaiBunrui"   value="intDaiBunrui">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            企業食材コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idKigyoShokuzaiCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strKigyoShokuzaiCodeFrom" class="txtAlphabet txtNum13" maxlength="13"
                 value="<% cwStr(apstrKigyoShokuzaiCodeFrom) %>" />
            </div>
            <div id="idKigyoShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strKigyoShokuzaiCode" class="txtCode" maxlength="<% cwStr(P_CON_MAX_CODE_MULTIPLE * 13) %>"><% cwStr(apstrKigyoShokuzaiCode) %></textarea>
                <input type="hidden" id="strKigyoShokuzaiCodeTemp" />
            </div>
            <div id="idKigyoShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strKigyoShokuzaiCodeTo" class="txtAlphabet txtNum13" maxlength="13"
                 value="<% cwStr(apstrKigyoShokuzaiCodeTo) %>" disabled />
            </div>
            <div id="idKigyoShokuzaiCodeShiteiMethod" class="left">
                <label for="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intKigyoShokuzaiCodeShiteiMethod"
                     id="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="intKigyoShokuzaiCodeShiteiMethod"
                     id="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="intKigyoShokuzaiCodeShiteiMethod"
                     id="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intKigyoShokuzaiCodeShiteiMethod"
                     id="intKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            企業食材名称
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strKigyoShokuzaiName" class="txtName" maxlength="50"
             value="<% cwStr(apstrKigyoShokuzaiName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            半製品区分
        </td>
        <td class="cell_field" colspan="1">
            <label for="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>">
                <input type="radio" name="intHanseihinKubun"
                 id="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>"
                 value="<% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>"
                 <% cwStr(cfCompareToChecked(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_ALL)) %>
                 />全て
            </label>
            <label for="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY) %>">
                <input type="radio" name="intHanseihinKubun"
                 id="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY) %>"
                 value="<% cwStr(P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY) %>"
                 <% cwStr(cfCompareToChecked(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY)) %>
                 />食材のみ
            </label>
            <label for="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY) %>">
                <input type="radio" name="intHanseihinKubun"
                 id="intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY) %>"
                 value="<% cwStr(P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY) %>"
                 <% cwStr(cfCompareToChecked(apintHanseihinKubun, P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY)) %>
                 />半製品(店内生産品)のみ
            </label>
        </td>
        <td class="cell_header">
            経費科目食材
        </td>
        <td class="cell_field" colspan="1">
            <label for="intIncludeKeihiKamokuShokuzai_<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE) %>">
                <input type="radio" name="intIncludeKeihiKamokuShokuzai"
                 id="intIncludeKeihiKamokuShokuzai_<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE) %>"
                 value="<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE) %>"
                 <% cwStr(cfCompareToChecked(apintIncludeKeihiKamokuShokuzai, P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE)) %>
                 />含む
            </label>
            <label for="intIncludeKeihiKamokuShokuzai_<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE) %>">
                <input type="radio" name="intIncludeKeihiKamokuShokuzai"
                 id="intIncludeKeihiKamokuShokuzai_<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE) %>"
                 value="<% cwStr(P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE) %>"
                 <% cwStr(cfCompareToChecked(apintIncludeKeihiKamokuShokuzai, P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE)) %>
                 />含まない
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            実績情報をもとにした絞込み条件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            棚卸入力状況
        </td>
        <td class="cell_field" colspan="3">
            <label for="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT) %>">
                <input type="radio" name="intTanaoroshiInputStatus"
                 id="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT) %>"
                 value="<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT) %>"
                 <% cwStr(cfCompareToChecked(apintTanaoroshiInputStatus, P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT)) %>
                 />未入力食材を表示
            </label>
            <label for="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_INPUT) %>">
                <input type="radio" name="intTanaoroshiInputStatus"
                 id="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_INPUT) %>"
                 value="<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_INPUT) %>"
                 <% cwStr(cfCompareToChecked(apintTanaoroshiInputStatus, P_CON_TANAOROSHI_INPUT_STATUS_INPUT)) %>
                 />入力済み食材を表示
            </label>
            <label for="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_ALL) %>">
                <input type="radio" name="intTanaoroshiInputStatus"
                 id="intTanaoroshiInputStatus_<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_ALL) %>"
                 value="<% cwStr(P_CON_TANAOROSHI_INPUT_STATUS_ALL) %>"
                 <% cwStr(cfCompareToChecked(apintTanaoroshiInputStatus, P_CON_TANAOROSHI_INPUT_STATUS_ALL)) %>
                 />全て表示
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            発注分類未設定<br>食材の表示条件
        </td>
        <td class="cell_field" colspan="3">
            <% If apobjZaikoCtl.intTanaRironUseKubun = P_CON_TANA_RIRON_USE_KUBUN_RIRON Then %>
            <div>
                <label for="blnShowOnlyZaikoPositive">
                    <input type="checkbox" id="blnShowOnlyZaikoPositive" value="1" <% cwStr(cfIIf(apblnShowOnlyZaikoPositive, "checked", "")) %> />
                    理論在庫数＞０の食材を表示
                </label>
            </div>
            <% Else %>
            <input type="hidden" id="blnShowOnlyZaikoPositive" value="0" />
            <% End If %>
            <div>
                <label for="blnFilterNoUseShokuzai">
                    <input type="checkbox" id="blnFilterNoUseShokuzai" value="1" <% cwStr(cfIIf(apblnFilterNoUseShokuzai, "checked", "")) %> />
                    当月を含む過去
                </label>
                <select id="intMonthOfNoUseForFilter" class="selNum3">
                    <% Call csMakeNumberList(1, 12, 2, cfZeroFill(apintMonthOfNoUseForFilter, 2), NULL) %>
                </select>
                ヶ月で動きのある食材を表示
            </div>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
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
If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
    '企業検索レイヤー用
    Call csCreateKigyoSearchLayerHtml_Param(True)
End If
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If
'部門検索レイヤー用
Call csCreateBumonSearchLayerHtml_Param(True)
'発注分類検索レイヤー用
Call csCreateHacchuBunrui_tg_SearchLayerHtml_Param(True)
'食材大分類検索レイヤー用
Call csCreateDaiBunruiSearchLayerHtml_Param(True)
'食材中分類検索レイヤー用
Call csCreateChuBunruiSearchLayerHtml_Param(True)

'--------------------------------------------------
' 棚卸カレンダーレイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuTanaCalendarLayer_pc()

End Sub



Sub asCreateHtml_KensakuTanaCalendarLayer_pc()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuTanaCalendarLayer_pc()
'*  機能概要    : 棚卸カレンダーレイヤのHTMLを出力する(PC版)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
<div id="divTanaCalendarLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">棚卸カレンダー</div>
        </div>
    </div>
    <div id="divTanaCalendarLayerMeisai" style="margin-top: 10px;">
        <table id="tableTanaCalendarLayerMeisai" class="tbl_radius tbl_shadow tbl_border" style="width: 100%; margin-bottom: 5px;">
        <colgroup>
            <col width="*">
            <col width="90px">
            <col width="90px">
        </colgroup>
        <tbody id="tbodyTanaCalendarLayerMeisai">
        </tbody>
        </table>
        <table class="nodisp">
        <tbody id="tbodyTanaCalendarLayerTemplate">
            <tr id="trTanaCalendarLayerMeisaiHeader">
                <td class="cell_header cell_center">
                    棚卸日
                </td>
                <td class="cell_header cell_center">
                    棚卸件数
                </td>
                <td class="cell_header cell_center">
                    棚卸金額
                </td>
            </tr>
            <tr class="trTanaCalendarLayerMeisai">
                <td class="cell_field cell_left cellTanaCalendar_dateStr"></td>
                <td class="cell_field cell_right cellTanaCalendar_count"></td>
                <td class="cell_field cell_right cellTanaCalendar_kingaku"></td>
            </tr>
        </tbody>
        </table>
        ※棚卸実績は全部門の集計値です。
    </div>
</div>

<%
End Sub
%>
