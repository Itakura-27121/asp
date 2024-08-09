<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:1000px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <%'▼表示条件部▼ %>
        <tr>
            <td class="cell_header2 cell_center" colspan="4">
                表示条件
            </td>
        </tr>
        <%'■表示件数 %>
        <tr>
            <td class="cell_header" width="180px">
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
        <%If Not apblnIsTenpo Then %>
        <%'■調理工程表検索対象（本部ログイン時のみ） %>
        <tr>
            <td class="cell_header" width="180px" rowspan="3">
                調理工程表検索対象
            </td>
            <td class="cell_field" colspan="3">
                <label for="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>">
                    <input type="radio" name="lngKouteihyoSearchTarget"
                     id="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>"
                     value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>"
                     <% cwStr(cfCompareToChecked(aplngKouteihyoSearchTarget, P_CON_KOUTEIHYO_SEARCH_TARGET_ALL)) %>
                     />全て
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <label for="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>">
                    <input type="radio" name="lngKouteihyoSearchTarget"
                     id="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>"
                     value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>"
                     <% cwStr(cfCompareToChecked(aplngKouteihyoSearchTarget, P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED)) %>
                     />未作成
                </label>
                （
                    <label for="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP) %>">
                        <input type="radio" name="lngNotCreated_TemporarySaveKubun"
                         id="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP) %>"
                         value="<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP) %>"
                         <% cwStr(cfCompareToChecked(aplngNotCreated_TemporarySaveKubun, P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP)) %>
                         />一時保存含む
                    </label>
                    <label for="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP) %>">
                        <input type="radio" name="lngNotCreated_TemporarySaveKubun"
                         id="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP) %>"
                         value="<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP) %>"
                         <% cwStr(cfCompareToChecked(aplngNotCreated_TemporarySaveKubun, P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP)) %>
                         />一時保存含まない
                    </label>
                    <label for="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY) %>">
                        <input type="radio" name="lngNotCreated_TemporarySaveKubun"
                         id="lngNotCreated_TemporarySaveKubun_<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY) %>"
                         value="<% cwStr(P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY) %>"
                         <% cwStr(cfCompareToChecked(aplngNotCreated_TemporarySaveKubun, P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY)) %>
                         />一時保存のみ
                    </label>
                ）
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <label for="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>">
                    <input type="radio" name="lngKouteihyoSearchTarget"
                     id="lngKouteihyoSearchTarget_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>"
                     value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>"
                     <% cwStr(cfCompareToChecked(aplngKouteihyoSearchTarget, P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED)) %>
                     />作成済み
                </label>
                （
                    <label for="blnCreatedStatus_ExistTemp">
                        <input type="checkbox" class="chkCreatedStatus" id="blnCreatedStatus_ExistTemp" value="1" checked="checked" />
                        一時保存データ有
                    </label>
                    <label for="blnCreatedStatus_Complete_Open">
                        <input type="checkbox" class="chkCreatedStatus" id="blnCreatedStatus_Complete_Open" value="1" checked="checked" />
                        作成完了[公開中]
                    </label>
                    <label for="blnCreatedStatus_Complete_NotOpenLatest">
                        <input type="checkbox" class="chkCreatedStatus" id="blnCreatedStatus_Complete_NotOpenLatest" value="1" checked="checked" />
                        作成完了[最新データ未公開]
                    </label>
                    <label for="blnCreatedStatus_Complete_NotOpen">
                        <input type="checkbox" class="chkCreatedStatus" id="blnCreatedStatus_Complete_NotOpen" value="1" checked="checked" />
                        作成完了[未公開]
                    </label>
                    <label for="blnCreatedStatus_StopOpening">
                        <input type="checkbox" class="chkCreatedStatus" id="blnCreatedStatus_StopOpening" value="1"  />
                        公開停止
                    </label>
                ）
            </td>
        </tr>
        <%'■調理工程表レイアウト（本部ログイン時のみ） %>
        <tr>
            <td class="cell_header" width="180px">
                調理工程表レイアウト
            </td>
            <td class="cell_field" colspan="3">
                <select class="sel_100per" id="lngKouteihyoLayoutCode">
                <%
                Call csMakeTblList3(apLayoutListDBResult.RecordTbl, apLayoutListDBResult.RecordCnt, 0, 1, "0", "0", "選択無し")
                %>
                </select>
            </td>
        </tr>
        <%End If %>
        <%'■最終更新日/最終公開日 %>
        <tr>
            <td class="cell_header" width="180px">
                <% cwStr(cfIIf(apblnIsTenpo, "最終公開日", "最終更新日")) %>
            </td>
            <td class="cell_field" colspan="3">
                <select id="dateLatestUpdateDateFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateLatestUpdateDateFrom), "") %>
                </select>年
                <select id="dateLatestUpdateDateFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateLatestUpdateDateFrom), "") %>
                </select>月
                <select id="dateLatestUpdateDateFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateLatestUpdateDateFrom), "") %>
                </select>日
                <span id="dateLatestUpdateDateFrom_W">　</span>
                <img name="imgLatestUpdateDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                ～
                <select id="dateLatestUpdateDateTo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateLatestUpdateDateTo), "") %>
                </select>年
                <select id="dateLatestUpdateDateTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateLatestUpdateDateTo), "") %>
                </select>月
                <select id="dateLatestUpdateDateTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateLatestUpdateDateTo), "") %>
                </select>日
                <span id="dateLatestUpdateDateTo_W">　</span>
                <img name="imgLatestUpdateDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <%'■検索対象（調理工程区分） %>
        <%'本部ログイン時：業態メニュー, 店舗メニュー, 半製品%>
        <%'店舗ログイン時：メニュー, 半製品%>
        <tr>
            <td class="cell_header" width="180px">
               検索対象
            </td>
            <td class="cell_field" colspan="3">
                <%If Not apblnIsTenpo Then %>
                <label for="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>">
                    <input type="radio" name="lngChouriKouteiKubun"
                     id="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                     value="<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                     <% cwStr(cfCompareToChecked(aplngChouriKouteiKubun, P_CON_CHOURI_KBN_GYOTAI)) %>
                     />業態メニュー
                </label>
                <%End If %>
                <label for="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>">
                    <input type="radio" name="lngChouriKouteiKubun"
                     id="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                     value="<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                     <% cwStr(cfIIf(apblnIsHaisouBumon," disabled","")) %>
                     <% cwStr(cfCompareToChecked(aplngChouriKouteiKubun, P_CON_CHOURI_KBN_TENPO)) %>
                     /><% cwStr(cfIIf(apblnIsTenpo,"メニュー","店舗メニュー")) %>
                </label>
                <label for="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>">
                    <input type="radio" name="lngChouriKouteiKubun"
                     id="lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>"
                     value="<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>"
                     <% cwStr(cfCompareToChecked(aplngChouriKouteiKubun, P_CON_CHOURI_KBN_HANSEIHIN)) %>
                     />半製品
                </label>
            </td>
        </tr>
        <%If Not apblnIsTenpo Then %>
        <%'■明細部表示項目選択（本部ログイン時のみ） %>
        <tr>
            <td class="cell_header" width="180px" rowspan="3">
                明細部表示項目選択
            </td>
            <td class="cell_field" colspan="3">
                <label for="blnIsDisplay_CreateStatus">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_CreateStatus" value="1" checked="checked" />
                    作成ステータス
                </label>
                <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <%'各操作ボタン（PC利用時のみ）%>
                <label for="blnIsDisplay_OpenTCF090Buttons">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_OpenTCF090Buttons" value="1" checked="checked" />
                    各操作ボタン
                </label>
                <%End If%>
                <label for="blnIsDisplay_KoukaiStatus">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_KoukaiStatus" value="1" checked="checked" />
                    公開ステータス
                </label>
                <label for="blnIsDisplay_KoukaiSetteiButtons">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_KoukaiSetteiButtons" value="1" checked="checked" />
                    各公開設定ボタン
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <label for="blnIsDisplay_OpenTCR120Button">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_OpenTCR120Button" value="1" checked="checked" />
                    工程表出力
                </label>
                <label for="blnIsDisplay_OpenTCF100Button">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_OpenTCF100Button" value="1" checked="checked" />
                    変更履歴
                </label>
                
                <label for="blnIsDisplay_UpdateDatetime">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_UpdateDatetime" value="1" checked="checked" />
                    調理工程表更新日時
                </label>
                <label for="blnIsDisplay_LatestKoukaiDatetime">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_LatestKoukaiDatetime" value="1" checked="checked" />
                    最終公開日時
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <label for="blnIsDisplay_MenuNewOldKubun">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_MenuNewOldKubun" value="1" checked="checked" />
                    新区分
                </label>
                <label for="blnIsDisplay_StartDate">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_StartDate" value="1" checked="checked" />
                    メニュー/半製品開始日
                </label>
                
                <label for="blnIsDisplay_SelectedLayout">
                    <input type="checkbox" class="chkMeisaiDisplayColumn" id="blnIsDisplay_SelectedLayout" value="1" checked="checked" />
                    選択レイアウト
                </label>
            </td>
        </tr>
        <%End If %>
                <tr>
            <td class="cell_header" width="180px">
               税表示区分
            </td>
            <td class="cell_field" colspan="3">
                <label for="lngZeihyojiKubun_<% cwStr(G_CON_TAX_HYOJI_KUBUN_INCLUDE) %>">
                    <input type="radio" name="lngZeihyojiKubun" id="lngZeihyojiKubun_<% cwStr(G_CON_TAX_HYOJI_KUBUN_INCLUDE) %>" 
                           value="<% cwStr(G_CON_TAX_HYOJI_KUBUN_INCLUDE) %>" <% cwStr(cfCompareToChecked(aplngZeihyojiKubun, G_CON_TAX_HYOJI_KUBUN_INCLUDE)) %> />
                    税込
                </label>
                <label for="lngZeihyojiKubun_<% cwStr(G_CON_TAX_HYOJI_KUBUN_EXCLUDE ) %>">
                    <input type="radio" name="lngZeihyojiKubun" id="lngZeihyojiKubun_<% cwStr(G_CON_TAX_HYOJI_KUBUN_EXCLUDE ) %>" 
                           value="<% cwStr(G_CON_TAX_HYOJI_KUBUN_EXCLUDE ) %>" <% cwStr(cfCompareToChecked(aplngZeihyojiKubun, G_CON_TAX_HYOJI_KUBUN_EXCLUDE )) %> />
                    税抜
                </label>
            </td>
        </tr>
    </table>
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 6px;">
        <%'▼メニュー抽出条件部▼ %>
        <tr>
            <td class="cell_header2 cell_center cell_MenuSearchJouken" colspan="4">
                メニュー絞込み条件
            </td>
        </tr>
        <%If Not apblnIsTenpo Then %>
        <%'■業態名（本部ログイン時のみ） %>
        <tr>
             <td class="cell_header_search GyotaiSearchAreaOpener cell_MenuSearchJouken_Gyotai" width="180px">
                業態名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" width="40px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="arrMultiGyotai" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field cell_MenuSearchJouken_Gyotai" style="padding: 3px;" colspan="3">
                <select id="arrMultiGyotai" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_InitValue"           value="0">
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_FlagNoSelect"        value="1">
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_NoSelectLabelType"   value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>" >
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_FlagHacchuBunrui"    value="0">
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_ValueType"           value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
                <input type="hidden" aspitignore="true" id="arrMultiGyotai_FlagKeepSelected"    value="0">
            </td>
        </tr>
        <%'■店舗名（本部ログイン時のみ） %>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpener cell_MenuSearchJouken_Tenpo" width="180px">
                店舗名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" width="40px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="arrMultiTenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field cell_MenuSearchJouken_Tenpo" style="padding: 3px;" colspan="3">
                <select id="arrMultiTenpo" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="arrMultiTenpo_InitValue"            value="0">
                <input type="hidden" aspitignore="true" id="arrMultiTenpo_FlagNoSelect"         value="1">
                <input type="hidden" aspitignore="true" id="arrMultiTenpo_NoSelectLabelType"    value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
                <input type="hidden" aspitignore="true" id="arrMultiTenpo_ValueType"            value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="arrMultiTenpo_FlagKeepSelected"     value="0">
            </td>
        </tr>
        <%End If%>
        <tr>
            <%'■メニューグループ%>
            <td class="cell_header cell_MenuSearchJouken" width="180px">
                メニューグループ
            </td>
            <td class="cell_field cell_MenuSearchJouken" style="padding: 3px;">
                <select id="strMenuGroup" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="strMenuGroup_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="strMenuGroup_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="strMenuGroup_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_GROUP) %>">
                <input type="hidden" aspitignore="true" id="strMenuGroup_ValueType"         value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT) %>">
            </td>
            <%'■メニュー部門%>
            <td class="cell_header cell_MenuSearchJouken" width="160px">
                メニュー部門
            </td>
            <td class="cell_field cell_MenuSearchJouken" style="padding: 3px;">
                <select id="strMenuBumon" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="strMenuBumon_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="strMenuBumon_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="strMenuBumon_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUMON) %>">
                <input type="hidden" aspitignore="true" id="strMenuBumon_ValueType"         value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT) %>">
                <input type="hidden" aspitignore="true" id="strMenuBumon_GyotaiTenpoKubun"  value="<% cwStr(G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION) %>">
            </td>
        </tr>
        <tr>
            <%'■メニュー分類1%>
            <td class="cell_header cell_MenuSearchJouken" width="180px">
                メニュー分類1
            </td>
            <td class="cell_field cell_MenuSearchJouken" style="padding: 3px;">
                <select id="strMenuBunrui1" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="strMenuBunrui1_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="strMenuBunrui1_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="strMenuBunrui1_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI) %>">
                <input type="hidden" aspitignore="true" id="strMenuBunrui1_ValueType"     value="<% cwStr(G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            </td>
            <%'■メニュー分類2%>
            <td class="cell_header cell_MenuSearchJouken">
                メニュー分類2
            </td>
            <td class="cell_field cell_MenuSearchJouken" style="padding: 3px;">
                <select id="strMenuBunrui2" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="strMenuBunrui2_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="strMenuBunrui2_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="strMenuBunrui2_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI) %>">
                <input type="hidden" aspitignore="true" id="strMenuBunrui2_ValueType"     value="<% cwStr(G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            </td>
        </tr>
        <%'■メニューコード%>
        <tr>
            <td class="cell_header cell_MenuSearchJouken" width="180px">
                メニューコード
            </td>
            <td class="cell_field cell_MenuSearchJouken" colspan="3">
                <div id="idMenuCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strMenuCodeFrom" class="txtAlphabet txtCode" maxlength="14"/>
                </div>
                <div id="idMenuCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strMenuCode" class="txtCode"></textarea>
                    <input type="hidden" id="strMenuCodeTemp" />
                </div>
                <div id="idMenuCodeTextTo" class="left wrapTxtCodeTo">
                　    ～　
                    <input type="text" id="strMenuCodeTo" class="txtAlphabet txtCode" maxlength="14" disabled />
                </div>
                <div id="idMenuCodeShiteiMethod" class="left">
                    <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngMenuCodeShiteiMethod"
                         id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngMenuCodeShiteiMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngMenuCodeShiteiMethod"
                         id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngMenuCodeShiteiMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                         />複数指定
                    </label>
                    <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        <input type="radio" name="lngMenuCodeShiteiMethod"
                         id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngMenuCodeShiteiMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                         />前方一致
                    </label>
                    <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngMenuCodeShiteiMethod"
                         id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         <% cwStr(cfCompareToChecked(aplngMenuCodeShiteiMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                         />範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <%'■メニュー名称%>
        <tr>
            <td class="cell_header cell_MenuSearchJouken" width="180px">
                メニュー名称
            </td>
            <td class="cell_field cell_MenuSearchJouken" colspan="3">
                ＊
                <input type="text" id="strMenuName" class="txtName" maxlength="50"/>
                ＊
            </td>
        </tr>
        <%'▼半製品抽出条件部▼ %>
         <tr>
            <td class="cell_header2 cell_center cell_HanseihinSearchJouken" colspan="4">
                半製品絞込み条件
            </td>
        </tr>
        <%'■食材大分類【中分類】%>
        <tr>
            <td class="cell_header_search DaiChuBunruiSearchAreaOpener cell_HanseihinSearchJouken" width="180px">
                食材大分類【中分類】
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" width="40px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="arrMultiDaiChuBunrui" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field cell_HanseihinSearchJouken" style="padding: 3px;" colspan="3">
                <select id="arrMultiDaiChuBunrui" class="sel_100per" size="4" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="arrMultiDaiChuBunrui_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="arrMultiDaiChuBunrui_FlagNoSelect"      value="2">
                <input type="hidden" aspitignore="true" id="arrMultiDaiChuBunrui_NoSelectLabelType" value="<%cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHOKUZAIBUNRUI) %>">
                <input type="hidden" aspitignore="true" id="arrMultiDaiChuBunrui_ValueType"         value="<% cwStr(G_CON_SHOKUZAI_DAI_CHU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_CHU_BUNRUI) %>">
            </td>
        </tr>
        <%'■半製品食材コード%>
        <tr>
            <td class="cell_header cell_HanseihinSearchJouken" width="180px">
                半製品食材コード
            </td>
            <td class="cell_field cell_HanseihinSearchJouken" colspan="3">
                <div id="idHanseihinCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strHanseihinCodeFrom" class="txtAlphabet txtCode" maxlength="13"/>
                </div>
                <div id="idHanseihinCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strHanseihinCode" class="txtCode"></textarea>
                    <input type="hidden" id="strHanseihinCodeTemp" />
                </div>
                <div id="idHanseihinCodeTextTo" class="left wrapTxtCodeTo">
                　    ～　
                    <input type="text" id="strHanseihinCodeTo" class="txtAlphabet txtCode" maxlength="13" disabled />
                </div>
                <div id="idHanseihinCodeShiteiMethod" class="left">
                    <label for="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngHanseihinCodeShiteiMethod"
                         id="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngHanseihinCodeShiteiMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngHanseihinCodeShiteiMethod"
                         id="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngHanseihinCodeShiteiMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                         />複数指定
                    </label>
                    <label for="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        <input type="radio" name="lngHanseihinCodeShiteiMethod"
                         id="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngHanseihinCodeShiteiMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                         />前方一致
                    </label>
                    <label for="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngHanseihinCodeShiteiMethod"
                         id="lngHanseihinCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         <% cwStr(cfCompareToChecked(aplngHanseihinCodeShiteiMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                         />範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <%'■半製品食材名称%>
        <tr>
            <td class="cell_header cell_HanseihinSearchJouken" width="180px">
                半製品食材名称
            </td>
            <td class="cell_field cell_HanseihinSearchJouken" colspan="3">
                ＊
                <input type="text" id="strHanseihinName" class="txtName" maxlength="50"/>
                ＊
            </td>
        </tr>
        <%'▼メニュー・半製品共通条件部▼ %>
        <tr>
            <%'■基準日%>
            <td class="cell_header" width="180px">
                基準日
            </td>
            <td class="cell_field">
                <select id="dateKijunDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijunDate), NULL) %>
                </select>年
                <select id="dateKijunDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijunDate), NULL) %>
                </select>月
                <select id="dateKijunDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijunDate), NULL) %>
                </select>日
                <span id="dateKijunDate_W">　</span>
                <img name="imgKijunDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
            <%'■基準日時点の取扱い%>
            <td class="cell_header" width="160px">
                基準日時点の取扱い
            </td>
            <td class="cell_field">
                <label for="blnNowUsing">
                    <input type="checkbox" class="chkUsingKijunDate" id="blnNowUsing" value="1" checked="checked" />
                    取扱中
                </label>
                <label for="blnBeforeUsing">
                    <input type="checkbox" class="chkUsingKijunDate" id="blnBeforeUsing" value="1" checked="checked" />
                    取扱前
                </label>
                <label for="blnEndUsing">
                    <input type="checkbox" class="chkUsingKijunDate" id="blnEndUsing" value="1" />
                    終了
                </label>
            </td>
        </tr>
    </table>
    
    <%If Not apblnIsTenpo Then %>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 6px;">
        <%'▼レシピ食材情報条件部（本部ログイン時のみ）▼ %>
        <tr>
            <td class="cell_header2 cell_center" colspan="4">
                <span id="idSearchCriteriaCategoryOfShokuzai">特定の食材を含むメニューを検索</span>
            </td>
        </tr>
        <tr>
             <td class="cell_header_search KigyoShokuzaiSearchAreaOpener_Param" width="180px">
                食材指定
                <img src="<% cwStr( G_CON_IMG_ICON_SEARCH_ICON_TC) %>" width="40px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" aspitignore="true" class="Id_Label"  value="strKigyoShokuzaiLabel" />
			    <input type="hidden" aspitignore="true" class="Id_Value"  value="strKigyoShokuzaiCd" />
			    <input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			    <input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
                <input type="hidden" aspitignore="true" class="BaseDate"  value="<%cwStr(apdateKijunDate) %>" />
                <input type="hidden" aspitignore="true" class="ExcludeDaiBunruiDeleted"  value="1" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <span id="strKigyoShokuzaiLabel"></span>
                <input type="hidden" id="strKigyoShokuzaiCd" value="" />
                <input type="button" id="BtnClearKigyoShokuzai" value="クリア" onclick="asClearShiteiShokuzai();" />
            </td>
        </tr>
        <%'■食材コード%>
        <tr>
            <td class="cell_header" width="180px">
                食材コード
            </td>
            <td class="cell_field" colspan="3">
                <div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="13"/>
                </div>
                <div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strShokuzaiCode" class="txtCode"></textarea>
                    <input type="hidden" id="strShokuzaiCodeTemp" />
                </div>
                <div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　    ～　
                    <input type="text" id="strShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="13" disabled />
                </div>
                <div id="idShokuzaiCodeShiteiMethod" class="left">
                    <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                         id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngShokuzaiCodeShiteiMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                         id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngShokuzaiCodeShiteiMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>                         
                         />複数指定
                    </label>
                    <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                         id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngShokuzaiCodeShiteiMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                         />前方一致
                    </label>
                    <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                         id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         <% cwStr(cfCompareToChecked(aplngShokuzaiCodeShiteiMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                         />範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <%'■食材名称%>
        <tr>
            <td class="cell_header" width="180px">
                食材名称
            </td>
            <td class="cell_field" colspan="3">
                ＊
                <input type="text" id="strShokuzaiName" class="txtName" maxlength="50"/>
                ＊
            </td>
        </tr>
    </table>
    <span>※ダミー食材は食材名称で検索してください</span>
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 6px;">
        <%'▼調理工程表内の検索条件部（本部ログイン時のみ）▼ %>
        <tr>
            <td class="cell_header2 cell_center" colspan="4">
                調理工程表内のワード検索
            </td>
        </tr>
        <%'■検索ワード%>
        <tr>
            <td class="cell_header" width="180px">
                検索ワード
            </td>
            <td class="cell_field" colspan="3">
                <div id="idSearchKeyWordText" class="left">
                    ＊
                    <input type="text" id="strSearchKeyWord" class="txtName" maxlength="100"/>
                    <input type="hidden" id="strSearchKeyWordTemp" />
                    ＊
                </div>
                <div id="idKeyWordSearchMethod" class="left">
                    <label for="lngKeyWordSearchMethod_<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_AND) %>">
                        <input type="radio" name="lngKeyWordSearchMethod"
                         id="lngKeyWordSearchMethod_<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_AND) %>"
                         value="<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_AND) %>"
                         checked="checked"
                         />AND
                    </label>
                    <label for="lngKeyWordSearchMethod_<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_OR) %>">
                        <input type="radio" name="lngKeyWordSearchMethod"
                         id="lngKeyWordSearchMethod_<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_OR) %>"
                         value="<% cwStr(P_CON_KEY_WORD_SEARCH_METHOD_OR) %>"
                         />OR
                    </label>
                </div>
            </td>
        </tr>
    </table>
    <%End If %>
    
    <table>
    <tr>
        <td width="900px"></td>
        <td>
            <div style="width: 100%">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button" style="margin-top: 10px;"
                 alt="入力リセット" title="入力リセット" />
            </div>
        </td>
    </tr>
    </table>
    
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
' 調理工程表作成（tcf090）呼び出し用
'--------------------------------------------------
%>
<form name="frmOpenTCF090" action="../../../food/tc/tcf090/default.asp" target="TCF090" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="kigyocode" value="<%cwStr(aplngLogonKigyoCd) %>">
    <input type="hidden" name="gyotaicode" value="">
    <input type="hidden" name="tenpocode" value="">
    <input type="hidden" name="layoutcode" value="">
    <input type="hidden" name="kouteihyoid" value="">
    <input type="hidden" name="menukubun" value="">
    <input type="hidden" name="menucode"  value="">
    <input type="hidden" name="newoldkubun"  value="">
    <input type="hidden" name="zeihyojiKubun"  value="">

</form>

<%
'--------------------------------------------------
' 調理工程表変更履歴（tcf100）呼び出し用
'--------------------------------------------------
%>
<form name="frmOpenTCF100" action="../../../food/tc/tcf100/default.asp" target="WindowTCF100" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="hidKouteihyoId" value="">
    <input type="hidden" name="hidChouriKouteiKubun" value="">
    <input type="hidden" name="hidIsExistTenpoMenu"  value="">
</form>

<%
'--------------------------------------------------
' 調理工程表公開先設定（tcf110）呼び出し用
'--------------------------------------------------
%>
<form name="frmOpenTCF110" action="../../../food/tc/tcf110/default.asp" target="WindowTCF110" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="kouteihyoid" value="">
    <input type="hidden" name="lngChouriKouteiKubun" value="">
    <input type="hidden" name="gyotaicode"  value="">
    <input type="hidden" name="gyotainame"  value="">
    <input type="hidden" name="newoldkubun"  value="">
    <input type="hidden" name="menucode"  value="">
</form>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
'業態検索レイヤー用
Call csCreateGyotaiSearchLayerHtml_Param(False) '初期表示画面用
Call csCreateGyotaiSearchLayerHtml_Param(True)  'レイヤ用
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)  '初期表示画面用
Call csCreateTenpoSearchLayerHtml_Param(True)   'レイヤ用
'食材分類検索レイヤー用
Call csCreateDaiChuBunruiSearchLayerHtml_Param(False)  '初期表示画面用
'食材検索レイヤー用
Call csCreateKigyoShokuzaiSearchLayerHtml_Param(False)  '初期表示画面用

'--------------------------------------------------
' バッチ監視レイヤ
'--------------------------------------------------
Call asCreateHtml_WatchTCP130Layer()
'--------------------------------------------------
' レイアウト一括変更レイヤ
'--------------------------------------------------
Call asCreateHtml_ChangeLayoutAllLayer()
'--------------------------------------------------
' レイアウト選択レイヤ
'--------------------------------------------------
Call asCreateHtml_ChoiceLayoutLayer()
'--------------------------------------------------
' 調理工程表一括複写レイヤ
'--------------------------------------------------
Call asCreateHtml_CopyChoriKouteihyoAllLayer()
'--------------------------------------------------
' 調理工程表の複写レイヤ
'--------------------------------------------------
Call asCreateHtml_CopyChoriKouteihyoLayer()

End Sub

Sub asCreateHtml_WatchTCP130Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_WatchTCP130Layer()
'*  機能概要    : 調理工程表スナップショット作成バッチ（tcp130）監視レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
<div id="divWatchTCP130Layer" class="PopupWrapper">
    <div style="height:10px;">
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divWatchTCP130Layer_MessageBlock" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="divWatchTCP130Layer_Message" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divWatchTCP130Layer_Main" style="margin-top: 10px;">
        <span style="margin-top: 20px;">
            この画面を閉じても処理は継続されます。<br>
            状況、処理件数によっては時間がかかりますので、「閉じる」を押下し、しばらくしてから<br>
            再度一覧画面から検索を行ってください。<br>
            ※処理結果は当画面でのみ確認可能となります。一度閉じると処理結果は確認できませんので<br>
            &nbsp;&nbsp;&nbsp;ご注意ください。
        </span>
        <div id="divTCP130WaitMessage">
            <marquee scrollamount="10">
	            <span id="TCP130WaitMessageLabel" class="forMessage"></span>
            </marquee>
        </div>
    </div>
</div>

<%
End Sub



Sub asCreateHtml_ChangeLayoutAllLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ChangeLayoutAllLayer()
'*  機能概要    : レイアウト一括変更レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
<div id="divChangeLayoutAllLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">調理工程表レイアウト一括変更</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divChangeLayoutAllLayer_MessageBlock" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="divChangeLayoutAllLayer_Message" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divChangeLayoutAllLayer_Main" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub



Sub asCreateHtml_ChoiceLayoutLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ChoiceLayoutLayer()
'*  機能概要    : レイアウト選択レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
%>
<div id="divChoiceLayoutLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">調理工程表レイアウト選択</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divChoiceLayoutLayer_MessageBlock" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="divChoiceLayoutLayer_Message" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divChoiceLayoutLayer_Main" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub



Sub asCreateHtml_CopyChoriKouteihyoAllLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyChoriKouteihyoAllLayer()
'*  機能概要    : 調理工程表一括複写レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="divCopyChoriKouteihyoAllLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">調理工程表の複写</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divCopyChoriKouteihyoAllLayer_MessageBlock" class="nodisp messageBlock" style="width:600px; padding: 20px 10px 0px 10px; text-align:center;">
        <div id="divCopyChoriKouteihyoAllLayer_Message" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divCopyChoriKouteihyoAllLayer_Main" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub



Sub asCreateHtml_CopyChoriKouteihyoLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyChoriKouteihyoLayer()
'*  機能概要    : 調理工程表の複写レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="divCopyChoriKouteihyoLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">調理工程表の複写先メニュー選択</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divCopyChoriKouteihyoLayer_MessageBlock" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="divCopyChoriKouteihyoLayer_Message" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divCopyChoriKouteihyoLayer_Main" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub
%>
