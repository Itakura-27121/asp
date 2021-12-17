<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.12.17 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divWrapKensaku">
<form id="frmKensaku" name="frmKensaku" onsubmit="return false;">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:890px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="4">
            発注条件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="100px">
            <% cwStr(apstrNouhinDateLabel) %>
        </td>
        <td class="cell_field" width="280px">
            <select id="dateNouhinDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinDate), Null) %>
            </select>年
            <select id="dateNouhinDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinDate), Null) %>
            </select>月
            <select id="dateNouhinDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinDate), Null) %>
            </select>日
            <span id="dateNouhinDate_W">　</span>
            <img name="imgNouhinDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
        <td class="cell_header" width="100px">
            科目指定
        </td>
        <td class="cell_field">
            <select id="lngKamoku" class="sel_100per" <% cwStr(cfIIf(apblnEditablKamoku, "", "disabled")) %>>
            </select>
            <input type="hidden" aspitignore="true" id="lngKamoku_InitValue"     value="<% cwStr(aplngKamoku) %>">
            <input type="hidden" aspitignore="true" id="lngKamoku_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngKamoku_ValueType"     value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngKamoku_NoSelectLabelType"    value="1">
            <input type="hidden" aspitignore="true" id="lngKamoku_SummaryKubun"         value="9">
            <input type="hidden" aspitignore="true" id="lngKamoku_CostKubun"            value="9">
            <input type="hidden" aspitignore="true" id="lngKamoku_DisplayGyomuKubun"    value="0">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpenerSecond">
            仕入先名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strShiiresakiHaisou" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="strShiiresakiHaisou" style="width: 705px;">
            </select>
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_InitValue"    value="<% cwStr(apstrShiiresakiHaisou) %>">
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_FlagNoSelect" value="0">
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_Kijunbi"      value="<% cwStr(apstrKitenDay) %>">
            
            <input type="hidden" id="lngShiiresaki" value="">
            <input type="hidden" id="lngHaisou"     value="">
            
            <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_button" />
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            配送パターン
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngHaisouPattern" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngHaisouPattern_InitValue"          value="-999">
            <input type="hidden" aspitignore="true" id="lngHaisouPattern_FlagNoSelect"       value="1">
            <input type="hidden" aspitignore="true" id="lngHaisouPattern_IdShiiresakiSelect" value="strShiiresakiHaisou">
            <input type="hidden" aspitignore="true" id="lngHaisouPattern_SpecialValueType"   value="1">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search KigyoShokuzaiSearchAreaOpenerSecond_Param">
            食材指定
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_Label" value="lblKigyoShokuzaiName" />
            <input type="hidden" class="Id_Value" value="strKigyoShokuzai" />
            <input type="hidden" class="Id_Shiiresaki" value="lngShiiresaki" />
            <input type="hidden" class="ExcludeHanseihinHacchuDisabled" value="1" />
            <input type="hidden" class="ExcludeDaiBunruiDeleted" value="1" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field">
            <span id="lblKigyoShokuzaiName"></span>
            <input type="hidden" id="strKigyoShokuzai" value="<% cwStr(apstrKigyoShokuzai) %>" />
        </td>
        <td class="cell_field" colspan="2">
            [コード検索]
            <input type="text" id="strKigyoShokuzaiSearch" class="txtNum13" maxlength="13" aspitignore="true" value="" />
            <span class="attention">※Enterキー押下で、食材が検索されます。</span>
            <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_button" />
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            表示条件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" width="200px">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td class="cell_header">
            表示順
        </td>
        <td class="cell_field">
            <label for="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_TENPO_CD) %>">
                <input type="radio" name="lngSortOrder"
                 id="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_TENPO_CD) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_TENPO_CD) %>"
                 <% cwStr(cfCompareToChecked(aplngSortOrder, P_CON_SORT_ORDER_TENPO_CD)) %>
                 />店舗CD
            </label>
            <label for="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_GYOTAI_TENPO_CD) %>">
                <input type="radio" name="lngSortOrder"
                 id="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_GYOTAI_TENPO_CD) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_GYOTAI_TENPO_CD) %>"
                 <% cwStr(cfCompareToChecked(aplngSortOrder, P_CON_SORT_ORDER_GYOTAI_TENPO_CD)) %>
                 />業態CD,店舗CD
            </label>
            <label for="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_CHIKU_TENPO_CD) %>">
                <input type="radio" name="lngSortOrder"
                 id="lngSortOrder_<% cwStr(P_CON_SORT_ORDER_CHIKU_TENPO_CD) %>"
                 value="<% cwStr(P_CON_SORT_ORDER_CHIKU_TENPO_CD) %>"
                 <% cwStr(cfCompareToChecked(aplngSortOrder, P_CON_SORT_ORDER_CHIKU_TENPO_CD)) %>
                 />地区CD,店舗CD
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            絞込条件
        </td>
    </tr>
    <tr>
        <td class="cell_header_search GyotaiSearchAreaOpenerSecond">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="strGyotai" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="strGyotai_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="strGyotai_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="strGyotai_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="strGyotai_IdKigyoSelect" value="lngKigyo">
        </td>
        <td class="cell_header_search ChikuSearchAreaOpenerSecond">
            地区名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strChiku" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="strChiku" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="strChiku_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="strChiku_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="strChiku_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="strChiku_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="strTenpo" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="strTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="strTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="strTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="strTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
        <td class="cell_field" colspan="2">
        </td>
    </tr>
    <% If apblnExistsBumon Then %>
    <tr>
        <td class="cell_header">
            部門コード
        </td>
        <td class="cell_field bumonSetting" colspan="3">
            <div id="idBumonCdText" class="left wrapTxtCodeFrom">
                <input type="text" id="strBumonCdFrom" class="txtAlphabet txtNum8" maxlength="4"
                 value="<% cwStr(apstrBumonCdFrom) %>" />
            </div>
            <div id="idBumonCdTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strBumonCd" class="txtCode"><% cwStr(apstrBumonCd) %></textarea>
                <input type="hidden" id="strBumonCdTemp" aspitignore="true" />
            </div>
            <div id="idBumonCdTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strBumonCdTo" class="txtAlphabet txtNum8" maxlength="4"
                 value="<% cwStr(apstrBumonCdTo) %>" disabled />
            </div>
            <div id="idBumonCdShiteiMethod" class="left">
                <label for="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngBumonCdShiteiMethod"
                     id="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngBumonCdShiteiMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngBumonCdShiteiMethod"
                     id="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngBumonCdShiteiMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngBumonCdShiteiMethod"
                     id="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngBumonCdShiteiMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngBumonCdShiteiMethod"
                     id="lngBumonCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngBumonCdShiteiMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            部門名称
        </td>
        <td class="cell_field bumonSetting">
            ＊
            <input type="text" id="strBumonName" class="txtName" maxlength="30"
             value="<% cwStr(apstrBumonName) %>" />
            ＊
        </td>
        <td class="cell_header">
            部門設定なし
        </td>
        <td class="cell_field">
            <label for="blnOnlyNoBumon">
                <input type="checkbox" id="blnOnlyNoBumon" value="1" <% cwStr(cfIIf(apblnOnlyNoBumon, "checked", "")) %> />
                部門が無い店舗のみ表示する
            </label>
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header">
            オーダーブック
        </td>
        <td class="cell_field" colspan="3">
            <label for="blnWithoutNoOrderbook">
                <input type="checkbox" id="blnWithoutNoOrderbook" value="1" <% cwStr(cfIIf(apblnWithoutNoOrderbook, "checked", "")) %> />
                オーダーブック未登録店舗は表示しない
            </label>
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


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
'仕入先検索レイヤー用
Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(True)
'企業食材検索レイヤー用
Call csCreateKigyoShokuzaiSearchLayerHtml_Param_FlagNoSelect(True, 1, 2)
'業態検索レイヤー用
Call csCreateGyotaiSearchLayerHtml_Param(True)
'地区検索レイヤー用
Call csCreateChikuSearchLayerHtml_Param(True)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(True)
'食の安心情報レイヤ用
Call csCreate_SafetyFoodInfoLayer_Html(True, G_CON_DEVICE_PC)

End Sub
%>
