<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:740px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="120px">
                表示件数
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'THF420_OrderingAssumedDate')">
                    発注想定日
                </span>
            </td>
            <td class="cell_field" colspan="3">
                <select id="dateOrderingAssumedDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateOrderingAssumedDate), Null) %>
                </select>年
                <select id="dateOrderingAssumedDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateOrderingAssumedDate), Null) %>
                </select>月
                <select id="dateOrderingAssumedDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateOrderingAssumedDate), Null) %>
                </select>日
                <span id="dateOrderingAssumedDate_W">　</span>
                <img name="imgOrderingAssumedDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'THF420_DisplayPeriodCovered')">
                    表示対象期間
                </span>
            </td>
            <td class="cell_field" colspan="3">
                <select id="dateDisplayPeriodCoveredFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDisplayPeriodCoveredFrom), Null) %>
                </select>年
                <select id="dateDisplayPeriodCoveredFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDisplayPeriodCoveredFrom), Null) %>
                </select>月
                <select id="dateDisplayPeriodCoveredFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateDisplayPeriodCoveredFrom), Null) %>
                </select>日
                <span id="dateDisplayPeriodCoveredFrom_W">　</span>
                <img name="imgDisplayPeriodCoveredFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　    から　
                <select id="lngDisplayPeriodCoveredWeeks">
                    <option value="1">1週間</option>
                    <option value="2">2週間</option>
                    <option value="3" selected>3週間</option>
                    <option value="4">4週間</option>
                </select>
                <span id="idDisplayPeriodCoveredTo"></span>
                <input type="hidden" id="hidDisplayPeriodCoveredTo"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'THF420_ReferenceDate')">
                    基準日
                </span>
            </td>
            <td class="cell_field" colspan="3">
                <select id="dateReferenceDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateReferenceDate), Null) %>
                </select>年
                <select id="dateReferenceDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateReferenceDate), Null) %>
                </select>月
                <select id="dateReferenceDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateReferenceDate), Null) %>
                </select>日
                <span id="dateReferenceDate_W">　</span>
                <img name="imgReferenceDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <% If apblnIsTenpo Then '店舗ログイン時は入力方法は非表示、物流センター単位で固定%>
            <input type="hidden" name="lngInputMethod" value="<% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>" />
        <% Else %>
            <tr>
                <td class="cell_header" width="120px">
                    入力方法
                </td>
                <td class="cell_field" colspan="3">
                    <input type="radio" name="lngInputMethod" id="lngInputMethod_<% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>" value="<% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>" checked/>
                    <label for="lngInputMethod_<% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>">物流センター単位</label>
                    <input type="radio" name="lngInputMethod" id="lngInputMethod_<% cwStr(P_CON_INPUT_METHOD_INGREDIENTS) %>" value="<% cwStr(P_CON_INPUT_METHOD_INGREDIENTS) %>"/>
                    <label for="lngInputMethod_<% cwStr(P_CON_INPUT_METHOD_INGREDIENTS) %>">食材単位</label>
                </td>
            </tr>
        <% End If %>
        <tr>
            <td class="cell_header" width="120px">
                物流センター名
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngButsuryuCenter_thf420" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngButsuryuCenter_thf420_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="lngButsuryuCenter_thf420_FlagNoSelect"  value="0">
                <input type="hidden" aspitignore="true" id="lngButsuryuCenter_thf420_ValueType"     value="<% cwStr(G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCODE) %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                取扱商品グループ
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngToriatsukaiShohinGroup_thf420" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngToriatsukaiShohinGroup_thf420_InitValue"                 value="0">
                <input type="hidden" aspitignore="true" id="lngToriatsukaiShohinGroup_thf420_FlagNoSelect"              value="1">
                <input type="hidden" aspitignore="true" id="lngToriatsukaiShohinGroup_thf420_ValueType"                 value="<% cwStr(G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD) %>">
                <input type="hidden" aspitignore="true" id="lngToriatsukaiShohinGroup_thf420_IdButsuryuCenterSelect"    value="lngButsuryuCenter_thf420">
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                発注分類
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngHacchuBunrui_thf420" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngHacchuBunrui_thf420_InitValue"               value="0">
                <input type="hidden" aspitignore="true" id="lngHacchuBunrui_thf420_FlagNoSelect"            value="1">
                <input type="hidden" aspitignore="true" id="lngHacchuBunrui_thf420_ValueType"               value="<% cwStr(G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_GYOTAICD_HATYUBUNRUICD) %>">
                <input type="hidden" aspitignore="true" id="lngHacchuBunrui_thf420_IdButsuryuCenterSelect"  value="lngButsuryuCenter_thf420">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search Shiiresaki_thf420_SearchAreaOpener" width="120px">
                仕入先
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="lngShiiresaki_thf420" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngShiiresaki_thf420" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngShiiresaki_thf420_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="lngShiiresaki_thf420_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="lngShiiresaki_thf420_ValueType"     value="<% cwStr(G_CON_SHIIRESAKI_THF420_SELECT_VALUE_TYPE_CODE) %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                配送パターン
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngHaisou_pattern_thf420" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngHaisou_pattern_thf420_InitValue"             value="0">
                <input type="hidden" aspitignore="true" id="lngHaisou_pattern_thf420_FlagNoSelect"          value="1">
                <input type="hidden" aspitignore="true" id="lngHaisou_pattern_thf420_ValueType"             value="<% cwStr(G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_HAISOUPATTERNCD) %>">
                <input type="hidden" aspitignore="true" id="lngHaisou_pattern_thf420_IdShiiresakiSelect"    value="lngShiiresaki_thf420">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search DaiBunruiSearchAreaOpener" width="120px">
                食材大分類
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="lngShokuzaiDaiBunrui" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngShokuzaiDaiBunrui" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI) %>">
                <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                食材コード
            </td>
            <td class="cell_field" colspan="3">
                <div id="idIngredientsCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strIngredientsCodeFrom" class="txtAlphabet txtNum13" maxlength="13"
                     value="<% cwStr(apstrIngredientsCodeFrom) %>" />
                </div>
                <div id="idIngredientsCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strIngredientsCode" class="txtCode"><% cwStr(apstrIngredientsCode) %></textarea>
                    <input type="hidden" id="strIngredientsCodeTemp" />
                </div>
                <div id="idIngredientsCodeTextTo" class="left wrapTxtCodeTo">
                　    ～　
                    <input type="text" id="strIngredientsCodeTo" class="txtAlphabet txtNum13" maxlength="13"
                     value="<% cwStr(apstrIngredientsCodeTo) %>" disabled />
                </div>
                <div id="idIngredientsCodeShiteiMethod" class="left">
                    <input type="radio" name="lngIngredientsCodeShiteiMethod"
                        id="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                        value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                        <% cwStr(cfCompareToChecked(aplngIngredientsCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                        />
                    <label for="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        値指定
                    </label>
                    <input type="radio" name="lngIngredientsCodeShiteiMethod"
                        id="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                        value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                        <% cwStr(cfCompareToChecked(aplngIngredientsCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                        />
                    <label for="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        複数指定
                    </label>
                    <input type="radio" name="lngIngredientsCodeShiteiMethod"
                        id="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                        value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                        <% cwStr(cfCompareToChecked(aplngIngredientsCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                        />
                    <label for="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        前方一致
                    </label>
                    <input type="radio" name="lngIngredientsCodeShiteiMethod"
                        id="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                        value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                        <% cwStr(cfCompareToChecked(aplngIngredientsCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                        />
                    <label for="lngIngredientsCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                食材名
            </td>
            <td class="cell_field" colspan="3">
                ＊
                <input type="text" id="strIngredientsName" class="txtName" maxlength="50"
                 value="<% cwStr(apstrIngredientsName) %>" />
                ＊
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px" rowspan="3">
                絞込み条件
            </td>
            <td class="cell_field" colspan="3">
                <input type="radio" name="lngRefiner" id="lngRefiner_<% cwStr(P_CON_REFINER_NOT_SPECIFIED) %>" value="<% cwStr(P_CON_REFINER_NOT_SPECIFIED) %>" checked/>
                <label for="lngRefiner_<% cwStr(P_CON_REFINER_NOT_SPECIFIED) %>">指定無し</label>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <input type="radio" name="lngRefiner" id="lngRefiner_<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT) %>" value="<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT) %>"/>
                <label for="lngRefiner_<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT) %>">基準日時点で発注勧告数を割る食材のみ表示(設定がない食材は発注勧告数 = 0 で判定)</label>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <input type="radio" name="lngRefiner" id="lngRefiner_<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST) %>" value="<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST) %>"/>
                <label for="lngRefiner_<% cwStr(P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST) %>">基準日時点で発注勧告数を割る食材のみ表示(発注勧告数の設定がある食材のみ)</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                表示順
            </td>
            <td class="cell_field" colspan="3">
                <input type="radio" name="lngDisplayOrder" id="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode) %>" value="<% cwStr(P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode) %>" checked/>
                <label for="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode) %>">仕入先、大分類、食材CD順</label>
                <input type="radio" name="lngDisplayOrder" id="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_largeclassification_ingredientscode) %>" value="<% cwStr(P_CON_DISPLAY_ORDER_largeclassification_ingredientscode) %>"/>
                <label for="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_largeclassification_ingredientscode) %>">大分類、食材CD順</label>
                <input type="radio" name="lngDisplayOrder" id="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_ingredientscode) %>" value="<% cwStr(P_CON_DISPLAY_ORDER_ingredientscode) %>"/>
                <label for="lngDisplayOrder_<% cwStr(P_CON_DISPLAY_ORDER_ingredientscode) %>">食材CD順</label>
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

    <%'未更新データ存在フラグ%>
    <input type="hidden" id="idNotUpdatedDataExistFlg"   aspitignore="true" value="0" />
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
'仕入先検索レイヤー用
csCreateShiiresaki_thf420_SearchLayerHtml_Param(False)

'大分類検索レイヤー用
csCreateDaiBunruiSearchLayerHtml_Param(False)

'--------------------------------------------------
' 色説明レイヤ
'--------------------------------------------------
Call asCreateHtml_ColorDescriptionLayer()

'--------------------------------------------------
' 在庫移動入力レイヤ
'--------------------------------------------------
Call asCreateHtml_StockMoveInputLayer()

End Sub

'ここから独自追加した関数
Sub asCreateHtml_ColorDescriptionLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ColorDescriptionLayer()
'*  機能概要    : 色説明レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
<div id="divColorDescriptionLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">色説明</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_ColorDescription" style="margin-top: 10px;">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header">
                    基準日の表示
                </td>
            </tr>
            <tr>
                <td class="cell_field ColorDescription_field">
                    日付情報の背景色を<span class="ColorExampleFrame ReferenceDate_BackgroundColor"></span>で表示
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    平均出荷数
                </td>
            </tr>
            <tr>
                <td class="cell_field ColorDescription_field">
                    システム日付以降の未来日に平均出荷数を背景色<span class="ColorExampleFrame AverageShipmentCount_BackgroundColor"></span>で表示 <br />
                    平均出荷数：指定の基準日より過去１か月間の伝票の出荷数量の平均値
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    発注勧告数割れの表示
                </td>
            </tr>
            <tr>
                <td class="cell_field ColorDescription_field">
                    発注勧告数が設定されている食材で、基準日以降に理論在庫数が<br />
                    発注勧告数を割っている日の背景色を<span class="ColorExampleFrame OrderRecommendation_BackgroundColor"></span>で表示
                </td>
            </tr>
        </table>
    </div>
</div>

<%
End Sub

Sub asCreateHtml_StockMoveInputLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_StockMoveInputLayer()
'*  機能概要    : 在庫移動入力レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Dim xIdx
%>
<div id="divStockMoveInputLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">在庫移動入力</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
<form id="frmStockMoveInput">
    <div id="divMain_StockMoveInputLayer" style="margin-top: 10px;">
        <table width="100%" class="tbl_radius tbl_shadow">
            <tr>
                <td class="cell_header">
                    移動日
                </td>
                <td class="cell_field">
                    <span id="idMovingDay"></span>
                </td>
                <td class="cell_header">
                    物流センター（移動元）
                </td>
                <td class="cell_field" colspan="3">
                    <span id="idLogisticsCenterName"></span>
                    <input type="hidden" id="idLayerLogisticsCenterName"/>
                </td>
            </tr>
            <tr>
                <td colspan="5">
                    <br />
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    食材コード
                </td>
                <td class="cell_field">
                    <span id="idIngredientsCode"></span>
                </td>
                <td class="cell_header">
                    食材名【規格】
                </td>
                <td class="cell_field" colspan="3">
                    <span id="idIngredientsName"></span>
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    単価単位
                </td>
                <td class="cell_field">
                    <span id="idUnitPriceUnit"></span>
                </td>
                <td class="cell_header">
                    発注単位
                </td>
                <td class="cell_field">
                    <span id="idOrderUnit"></span>
                </td>
                <td class="cell_header">
                    入数
                </td>
                <td class="cell_field">
                    <span id="idNumberOfOrderUnit"></span>
                </td>
            </tr>
        </table>
        <br />
        <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header">
                    (移動元)理論在庫数
                </td>
                <td class="cell_field">
                    <span id="idTheoryStockCount"></span>　<span id="idTheoryStockCountUnit"></span>
                    <input type="hidden" id="idTheoryStockCountBeforeInput"/>
                </td>
            </tr>
        </table>
        <br />
        <div id="divDestinationLogisticsCenter">
        </div>
        <div>
            <!--更新処理用-->
            <input type="hidden" id="idLayerLogisticsCenterSupplierCode"/>      <!--物流ｾﾝﾀｰ仕入先CD-->
            <input type="hidden" id="idLayerLogisticsCenterCode"/>              <!--物流ｾﾝﾀｰCD-->
            <input type="hidden" id="idLayerIngredientsCode"/>                  <!--食材CD-->
            <input type="hidden" id="idLayerTargetDate"/>                       <!--対象日-->
            <input type="hidden" id="idLayerStoreCode"/>                        <!--店舗CD-->
            <input type="hidden" id="idLayerDepartmentCode"/>                   <!--部門CD-->
            <input type="hidden" id="idLayerLinkIndex_X"/>                      <!--クリックされたリンクのインデックス(横軸)-->
            <input type="hidden" id="idLayerLinkIndex_Y"/>                      <!--クリックされたリンクのインデックス(縦軸)-->
            <input type="hidden" id="idLayerLinkId"/>                           <!--クリックされたリンクのID-->
        </div>
        <div id="divAjaxErrorMessage" class="forMessage"></div>
    </div>
</form>
    <div id="div_StockMoveInputLayer_UpdateResult" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub
%>