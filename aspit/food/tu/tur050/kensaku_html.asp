<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31  新規作成 by 佐藤
'*              : Rev 16.12.7  店舗セレクト用絞込みボタンをなくすなどの改修対応 by 吉村
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************
    Dim xIdx
    Dim xEigyoshoCd

    If (aplngLogonEigyoshoCd = 0) Then
        xEigyoshoCd = -1
    Else
        xEigyoshoCd = aplngLogonEigyoshoCd
    End If

%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:675px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" style="width:135px;">
            表示件数
        </td>
        <td class="cell_field" style="width:200px;" colspan="3">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:135px;" rowspan="2">
            対象日
        </td>
        <td class="cell_field" style="width:200px;" colspan="3">
            <div id="idTaishoDateMethod" class="left">
                <label for="lngTaishoDateMethod_<% cwStr(P_CON_TAISHO_GETSUDO) %>">
                    <input type="radio" name="lngTaishoDateMethod" id="lngTaishoDateMethod_<% cwStr(P_CON_TAISHO_GETSUDO) %>" 
                        value="<% cwStr(P_CON_TAISHO_GETSUDO) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaishoDateMethod, P_CON_TAISHO_GETSUDO)) %>
                     />月度
                </label>
                <label for="lngTaishoDateMethod_<% cwStr(P_CON_TAISHO_HANI) %>">
                    <input type="radio" name="lngTaishoDateMethod" id="lngTaishoDateMethod_<% cwStr(P_CON_TAISHO_HANI) %>" 
                        value="<% cwStr(P_CON_TAISHO_HANI) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaishoDateMethod, P_CON_TAISHO_HANI)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="3">
            <div id="idTaishoDateHani" class="left nodisp">
                <select id="dateDateFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDateFrom), NULL) %>
                </select>年
                <select id="dateDateFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDateFrom), NULL) %>
                </select>月
                <select id="dateDateFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateDateFrom), NULL) %>
                </select>日
                <span id="dateDateFrom_W">　</span>
                <img name="imgDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　    ～　
                <select id="dateDateTo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDateTo), NULL) %>
                </select>年
                <select id="dateDateTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDateTo), NULL) %>
                </select>月
                <select id="dateDateTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateDateTo), NULL) %>
                </select>日
                <span id="dateDateTo_W">　</span>
                <img name="imgDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </div>
            <div id="idTaishoDateGetsudo">
                <select id="dateDetsudoDate_Y">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateGetsudoDate), NULL) %>
                </select>年
                <select id="dateDetsudoDate_M">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateGetsudoDate), NULL) %>
                </select>月度
                <label for="blnIsKaikakezumi">
                    <input type="checkbox" id="blnIsKaikakezumi" value="1" <% cwStr(cfIIf(apblnIsKaikakezumi, "checked", "")) %> />
                    買掛締済み企業のみ出力
                </label>

            </div>
        </td>
    </tr>
    <% If Not(apblnIsChoai) Then '帳合仕入先の場合、営業所を非表示' %>
    <tr>
        <td class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki" style="width:135px;">
            営業所名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TU) %>"  style="vertical-align: middle;width:40px;height:20px;float:right;">
            <input type="hidden" class="Id_SelectBox" value="lngEigyosho" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="150" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngEigyosho" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngEigyosho_InitValue"    value="<% cwStr(xEigyoshoCd) %>">
            <input type="hidden" aspitignore="true" id="lngEigyosho_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="lngEigyosho_NoSelectLabelType" value="12">
            <input type="hidden" aspitignore="true" id="lngEigyosho_ValueType"    value="<% cwStr(G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngEigyosho_EnableNoConfig"    value="1">
            <input type="hidden" aspitignore="true" id="lngEigyosho_NoDataToNoConfig"    value="1">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header_search" style="width:135px;">
            <table>
                <tr>
                    <td class="KigyoSearchAreaOpenerSecond_Shiiresaki" style="height:40px;">
                        企業名
                        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TU) %>" style="vertical-align: middle;width:40px;height:20px;float:right;">
                        <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
                        <input type="hidden" class="LayerTop"  value="" />
                        <input type="hidden" class="LayerLeft" value="150" />
                    </td>
                </tr>
                <tr>
                    <td>
                        <img src="<% cwStr(G_CON_IMG_BTN_KAIKAKEJOKYO_ICHIRAN) %>" name="imgKaikakejime" class="img_button"
                            alt="買掛締状況一覧" title="買掛締状況一覧" />
                    </td>
                </tr>
            </table>
        </td>
        <td class="cell_field" style="padding: 3px;width:200px;">
            <select id="lngKigyo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="lngKigyo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngKigyo_IsChoai"      value="<%= cfIIf(apblnIsChoai, 1, 0) %>">
        </td>
        <td class="cell_header_search Tenpo_tur050_SearchAreaOpenerSecond_Shiiresaki" style="width:135px;">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TU) %>" style="vertical-align: middle;width:40px;height:20px;float:right;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="150" />
        </td>
        <td class="cell_field" style="padding: 3px;width:200px;">
            <select id="lngTenpo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="lngKigyo">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdEigyoshoSelect" value="lngEigyosho">
            <input type="hidden" aspitignore="true" id="lngTenpo_IsChoai" value="<%= cfIIf(apblnIsChoai, 1, 0) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header" rowspan="2" style="width:135px;">
                消費税計算区分
            </span>
        </td>
        <td class="cell_field row_01" colspan="3">
            <div id="idTaxRateCalculateKubun_01">
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_ALL) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_ALL) %>">
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_ALL) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_ALL) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_ALL)) %>
                        />全て
                </label>
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO) %>" > 
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO)) %>
                        />企業請求単位
                </label>
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO) %>">
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO)) %>
                        />店舗請求単位
                </label>
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON) %>">
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON)) %>
                        />部門請求単位
                </label>
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO) %>">
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO)) %>
                        />営業所請求単位
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field row_02" colspan="3">
            <div id="idTaxRateCalculateKubun_02">
                <label for="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO) %>" id="lblGokeiSum_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO) %>">
                    <input type="radio" name="lngTaxRateCalculateKubun" id="lngTaxRateCalculateKubun_<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO) %>" 
                        value="<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngTaxRateCalculateKubun, P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO)) %>
                        />伝票単位
                </label>
            </div>
        </td>
    </tr>

    </table>
    <br>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="2">
            出力内容設定
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:135px;">
            <%If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_GokeiSum_U')">
            <%Else%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_GokeiSum_S')">
            <%End If%>
                合計金額欄
            </span>
        </td>
        <td class="cell_field">
            <div id="idGokeiSum">
                <label for="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>">
                    <input type="radio" name="lngGokeiSum" id="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>" 
                        value="<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngGokeiSum, P_CON_GOKEI_SUM_KIGYO)) %>
                        />企業単位
                </label>
                <label for="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>" id="lblGokeiSum_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>" > 
                    <input type="radio" name="lngGokeiSum" id="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>" 
                        value="<% cwStr(P_CON_GOKEI_SUM_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngGokeiSum, P_CON_GOKEI_SUM_TENPO)) %>
                        />店舗単位
                </label>
                <label for="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>" id="lblGokeiSum_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>">
                    <input type="radio" name="lngGokeiSum" id="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>" 
                        value="<% cwStr(P_CON_GOKEI_SUM_BUMON) %>" 
                        <% cwStr(cfCompareToChecked(aplngGokeiSum, P_CON_GOKEI_SUM_BUMON)) %>
                        />部門単位
                </label>
                <label for="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>" id="lblGokeiSum_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>">
                    <input type="radio" name="lngGokeiSum" id="lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>" 
                        value="<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngGokeiSum, P_CON_GOKEI_SUM_EIGYOUSYO)) %>
                        />営業所単位
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:135px;">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_KaiPage')">
                改ページ単位
            </span>
        </td>
        <td class="cell_field">
            <div id="idKaipage">
                <label for="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_KIGYO) %>" id="lblKaiPage_<% cwStr(P_CON_PAGE_TANI_KIGYO) %>">
                    <input type="radio" name="lngKaiPage" id="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_KIGYO) %>" 
                        value="<% cwStr(P_CON_PAGE_TANI_KIGYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngKaiPageTani, P_CON_PAGE_TANI_KIGYO)) %>
                        />企業単位
                </label>
                <label for="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_TENPO) %>"  id="lblKaiPage_<% cwStr(P_CON_PAGE_TANI_TENPO) %>">
                    <input type="radio" name="lngKaiPage" id="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_TENPO) %>" 
                        value="<% cwStr(P_CON_PAGE_TANI_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngKaiPageTani, P_CON_PAGE_TANI_TENPO)) %>
                        />店舗単位
                </label>
                <label for="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_BUMON) %>"  id="lblKaiPage_<% cwStr(P_CON_PAGE_TANI_BUMON) %>">
                    <input type="radio" name="lngKaiPage" id="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_BUMON) %>" 
                        value="<% cwStr(P_CON_PAGE_TANI_BUMON) %>" 
                        <% cwStr(cfCompareToChecked(aplngKaiPageTani, P_CON_PAGE_TANI_BUMON)) %>
                        />部門単位
                </label>
                <label for="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>"  id="lblKaiPage_<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>">
                    <input type="radio" name="lngKaiPage" id="lngKaiPage_<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>" 
                        value="<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngKaiPageTani, P_CON_PAGE_TANI_EIGYOUSYO)) %>
                        />営業所単位
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:135px;">
            <%If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_MeisaiDetail_U')">
            <%Else%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_MeisaiDetail_S')">
            <%End If%>
                明細出力内容
            </span>
        </td>
        <td class="cell_field">
            <div id="idMeisaiDetail">
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>" id="lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_TENPOSUM)) %>
                        />店舗合計
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>" id="lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_BUMONSUM)) %>
                        />部門合計
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>" id="lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_EIGYOUSYOSUM)) %>
                        />営業所合計
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSUM) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSUM) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSUM) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_DENPYOSUM)) %>
                        />伝票合計(店舗部門順)
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM)) %>
                        />伝票合計(仕入先営業所順)
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYO) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYO) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_DENPYO) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_DENPYO)) %>
                        />伝票明細(店舗部門順)
                </label>
                <label for="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRE) %>">
                    <input type="radio" name="lngMeisaiDetail" id="lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRE) %>" 
                        value="<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRE) %>" 
                        <% cwStr(cfCompareToChecked(aplngMeisaiDetail, P_CON_MEISAI_DETAIL_DENPYOSHIIRE)) %>
                        />伝票明細(仕入先営業所順)
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:135px;">
            <%If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_TenpoShokei_U')">
            <%Else%>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_TenpoShokei_S')">
            <%End If%>
                小計表示
            </span>
        </td>
        <td class="cell_field">
          <div id="idShokei">
                <label for="blnIsTenpoShokei" id="lblIsTenpoShokei">
                    <input type="checkbox" id="blnIsTenpoShokei" name="blnIsShokei" value="1" <% cwStr(cfIIf(apblnIsTenpoShokei, "checked", "")) %> />
                    店舗小計表示
                </label>
                <label for="blnIsBumonShokei" id="lblIsBumonShokei">
                    <input type="checkbox" id="blnIsBumonShokei" name="blnIsShokei" value="1" <% cwStr(cfIIf(apblnIsBumonShokei, "checked", "")) %> />
                    部門小計表示
                </label>
                <label for="blnIsEigyousyoShokei" id="lblIsEigyousyoShokei">
                    <input type="checkbox" id="blnIsEigyousyoShokei" name="blnIsShokei" value="1" <% cwStr(cfIIf(apblnIsEigyousyoShokei, "checked", "")) %> />
                    営業所小計表示
                </label>
                <label for="blnIsKamokuShokei" id="lblIsKamokuShokei" >
                    <input type="checkbox" id="blnIsKamokuShokei" name="blnIsShokei" value="1" <% cwStr(cfIIf(apblnIsKamokuShokei, "checked", "")) %> />
                    科目小計表示
                </label>
                <label for="blnIsDenpyoShokei" id="lblIsDenpyoShokei">
                    <input type="checkbox" id="blnIsDenpyoShokei" name="blnIsShokei" value="1" <% cwStr(cfIIf(apblnIsDenpyoShokei, "checked", "")) %> />
                    伝票小計表示
                </label>
           </div>                            
        </td>
    </tr>
    <%If (aplngKingakuDispFlg = P_CON_KINGAKU_DISP) Then
    '金額表示区分 :表示する 
    %>
        <tr>
            <td class="cell_header" style="width:135px;">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_KingakuDisp')">
                    金額表示区分
                </span>
            </td>
            <td class="cell_field" >
                <div id="Div5">
                    <label for="lngKingakuDisp_<% cwStr(P_CON_KINGAKU_DISP_HONBU) %>">
                        <input type="radio" name="lngKingakuDisp" id="lngKingakuDisp_<% cwStr(P_CON_KINGAKU_DISP_HONBU) %>" 
                            value="<% cwStr(P_CON_KINGAKU_DISP_HONBU) %>" 
                            <% cwStr(cfCompareToChecked(aplngKingakuDisp, P_CON_KINGAKU_DISP_HONBU)) %>
                            />本部金額
                    </label>
                    <label for="lngKingakuDisp_<% cwStr(P_CON_KINGAKU_DISP_TENPO) %>">
                        <input type="radio" name="lngKingakuDisp" id="lngKingakuDisp_<% cwStr(P_CON_KINGAKU_DISP_TENPO) %>" 
                            value="<% cwStr(P_CON_KINGAKU_DISP_TENPO) %>" 
                            <% cwStr(cfCompareToChecked(aplngKingakuDisp, P_CON_KINGAKU_DISP_TENPO)) %>
                            />店舗金額
                    </label>
                </div>
            </td>
        </tr>
    <%Else
    '金額表示区分 :表示しない 
    %>
        <input type="hidden" id="lngKingakuDisp"      value="<% cwStr(P_CON_KINGAKU_DISP_HONBU) %>" />
    <%End If%>

    </table>
    <%If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then%>
        <span style="color:red;">
            ※残高管理区分が「管理する」の設定企業で、改ページ単位を「企業単位」選択、<br />
    　       かつ営業所、店舗の絞込みがない場合にのみ、「前回繰越残高金額」、「入金金額」に金額を出力します。
        </span>
    <%Else %>
        <span style="color:red;">
            ※請求書の請求先情報・請求元情報・振込情報等は＜取引設定マスタ＞で設定が可能です。
        </span>
    <%End If%>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>

    <br />
    <br />    
    <%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <br />
        <br />
    <%End If %>

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="hidKingakuDispFlg"             value="<% cwStr(aplngKingakuDispFlg) %>" />
    <input type="hidden" id="hidMenuPhase"                  value="<% cwStr(aplngMenuPhase) %>" />

    <input type="hidden" id="hidSelTiashoDateMethod"        value="" />
    <input type="hidden" id="hidSelDateFrom"                value="" />
    <input type="hidden" id="hidSelDateTo"                  value="" />
    <input type="hidden" id="hidSelGetsudoDate"             value="" />
    <input type="hidden" id="hidSelKaikakezumi"             value="" />
    <input type="hidden" id="hidSelEigyoshoCd"              value="" />
    <input type="hidden" id="hidSelEigyoshoNm"              value="" />
    <input type="hidden" id="hidSelKigyoCd"                 value="" />
    <input type="hidden" id="hidSelTenpoCd"                 value="" />

    <input type="hidden" id="hidSelKaiPage"                 value="" />
    <input type="hidden" id="hidSelGokeiSum"                value="" />
    <input type="hidden" id="hidSelMeisaiDetail"            value="" />
    <input type="hidden" id="hidSelKingakuDisp"             value="" />
    <input type="hidden" id="hidSelTaxRateCalculateKubun"   value="" />

    <input type="hidden" id="hidSelTenpoShokei"             value="" />
    <input type="hidden" id="hidSelBumonShokei"             value="" />
    <input type="hidden" id="hidSelEigyousyoShokei"         value="" />
    <input type="hidden" id="hidSelKamokuShokei"            value="" />
    <input type="hidden" id="hidSelDenpyoShokei"            value="" />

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
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)
'店舗検索レイヤー用
Call csCreateTenpo_tur050_SearchLayerHtml_Shiiresaki(True)
'営業所検索レイヤー用
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(True)
'--------------------------------------------------
' 買掛締状況一覧レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuKaikakejimeLayer()
'--------------------------------------------------
' 金額計算設定内容レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuSetteiLayer()
'--------------------------------------------------
' 出力履歴レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuPreviewHistroryLayer()
'--------------------------------------------------
' 出力指定説明(売掛)レイヤ
'--------------------------------------------------
Call asCreateHtml_Urikake_DescriptionLayer()
'--------------------------------------------------
' 出力指定説明(請求書)レイヤ
'--------------------------------------------------
Call asCreateHtml_Seikyu_DescriptionLayer()
End Sub



Sub asCreateHtml_KensakuKaikakejimeLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuKaikakejimeLayer()
'*  機能概要    : 買掛締状況一覧レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
<div id="divKaikakejimeLayer" class="PopupWrapper">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">買掛締状況一覧</div>
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる">
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Kaikakejime" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Kaikakejime" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Kaikakejime" style="margin-top: 10px;">

    </div>
</div>

<%
End Sub
%>
<%
Sub asCreateHtml_KensakuSetteiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuSetteiLayer()
'*  機能概要    : 金額計算設定内容レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
<div id="divSetteiLayer" class="PopupWrapper">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">金額計算設定内容</div>
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる">
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Settei" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Settei" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Settei" style="margin-top: 10px;">

    </div>
</div>

<%
End Sub
%>
<%Sub asCreateHtml_KensakuPreviewHistroryLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuPreviewHistroryLayer()
'*  機能概要    : 出力履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
<div id="divPreviewHistoryLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">出力履歴</div>
        </div>
    </div>
    <div style="text-align:right; margin-right:10px; margin-top:10px;">直近７日分を表示</div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_PreviewHistrory" class="nodisp messageBlock" style="text-align: center; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_PreviewHistrory" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_PreviewHistrory" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_Urikake_DescriptionLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Urikake_DescriptionLayer()
'*  機能概要    : 出力指定説明(売掛)レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>

<div id="divUrikakeDescription" class="PopupWrapper" style="width: 420px;">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" class="img_button img_right PopupCloser">
    <img src="../tur050/images/UrikakemotochoDisabledDescription.gif?Rev=25.2.3" alt="出力指定説明(売掛)" name="imgSystem" 
        class="img_right" style="width:auto; height:auto;" > 
</div>
<%
End Sub
%>
<%
Sub asCreateHtml_Seikyu_DescriptionLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Seikyu_DescriptionLayer()
'*  機能概要    : 出力指定説明(請求書)レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>

<div id="divSeikyuDescription" class="PopupWrapper" style="width: 420px;">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" class="img_button img_right PopupCloser">
    <img src="../tur050/images/SeikyushoDisabledDescription.gif?Rev=25.2.3" alt="出力指定説明(請求書)" name="imgSystem" 
        class="img_right" style="width:auto; height:auto;" > 
</div>
<%
End Sub
%>




