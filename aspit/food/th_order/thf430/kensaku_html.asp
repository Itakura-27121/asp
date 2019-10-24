<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divWrapKensaku">
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:730px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="2">
            発注条件
        </td>
    </tr>
    <% If Not(apblnIsTenpo) Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" class="imgSearchGlass">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="lngTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            日付指定
        </td>
        <td class="cell_field" id="idDateType">
            <label for="lngDateType_<% cwStr(P_CON_DATE_TYPE_NOUHIN_DATE) %>">
                <input type="radio" name="lngDateType" class="lngDateType"
                 id="lngDateType_<% cwStr(P_CON_DATE_TYPE_NOUHIN_DATE) %>"
                 value="<% cwStr(P_CON_DATE_TYPE_NOUHIN_DATE) %>"
                 <% cwStr(cfCompareToChecked(P_CON_DATE_TYPE_NOUHIN_DATE, P_CON_DATE_TYPE_NOUHIN_DATE)) %>
                 />納品日
            </label>
            <label for="lngDateType_<% cwStr(P_CON_DATE_TYPE_HACCHU_DATE) %>">
                <input type="radio" name="lngDateType" class="lngDateType"
                 id="lngDateType_<% cwStr(P_CON_DATE_TYPE_HACCHU_DATE) %>"
                 value="<% cwStr(P_CON_DATE_TYPE_HACCHU_DATE) %>"
                 <% cwStr(cfCompareToChecked(P_CON_DATE_TYPE_NOUHIN_DATE, P_CON_DATE_TYPE_HACCHU_DATE)) %>
                 />発注想定日
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            <span id="dateHacchuSouteibi_Label">発注想定日</span>
        </td>
        <td class="cell_field">
            <select id="dateHacchuSouteibi_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrReqHatchuSoteibi), Null) %>
            </select>年
            <select id="dateHacchuSouteibi_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReqHatchuSoteibi), Null) %>
            </select>月
            <select id="dateHacchuSouteibi_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apstrReqHatchuSoteibi), Null) %>
            </select>日
            <span id="dateHacchuSouteibi_W">　</span>
            <img name="imgHacchuSouteibi_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="2">
            表示条件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示順
        </td>
        <td class="cell_field">
            <select id="lngSortOrder" class="sel_100per">
            <% Call csMakeTblList(apSortOrderDBResult.RecordTbl, apSortOrderDBResult.RecordCnt, 0, 1, "") %>
            </select>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="2">
            絞込条件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            発注分類
        </td>
        <td class="cell_field">
            <select id="strHacchuBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="strHacchuBunrui_FlagKeepSelected"     value="1">
            <input type="hidden" aspitignore="true" id="strHacchuBunrui_IdShiiresakiSelect"   value="strShiiresakiHaisou">
            <% If apblnIsTenpo Then %>
            <input type="hidden" aspitignore="true" id="strHacchuBunrui_TenpoCD"              value="<% cwStr(aplngLogonTenpoCd) %>">
            <% Else %>
            <input type="hidden" aspitignore="true" id="strHacchuBunrui_IdTenpoSelect"        value="lngTenpo">
            <% End If %>
            <input type="hidden" aspitignore="true" id="strHacchuBunrui_BumonCD"              value="0">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpenerSecond">
            仕入先名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" class="imgSearchGlass">
            <input type="hidden" class="Id_SelectBox" value="strShiiresakiHaisou" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="strShiiresakiHaisou" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_FlagNoSelect"   value="1">
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_DataType"       value="<% cwStr(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI) %>">
            <% If apblnIsTenpo Then %>
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_TenpoCD"        value="<% cwStr(aplngLogonTenpoCd) %>">
            <% Else %>
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_IdTenpoSelect"  value="lngTenpo">
            <% End If %>
            <input type="hidden" aspitignore="true" id="strShiiresakiHaisou_Kijunbi"        value="<% cwStr(apstrKitenDay) %>">
            
            <input type="hidden" id="lngShiiresaki" value="">
            <input type="hidden" id="lngHaisou"     value="">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            食材大分類
        </td>
        <td class="cell_field">
            <select id="lngShokuzaiDaiBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngShokuzaiDaiBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            食材中分類
        </td>
        <td class="cell_field">
            <select id="lngShokuzaiChuBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngShokuzaiChuBunrui_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="lngShokuzaiChuBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngShokuzaiChuBunrui_IdDaiBunrui"   value="lngShokuzaiDaiBunrui">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            食材コード
        </td>
        <td class="cell_field">
            <div id="idShokuzaiCdText" class="left wrapTxtCodeFrom">
                <input type="text" id="strShokuzaiCdFrom" class="txtAlphabet txtNum13 txt_left" maxlength="13" value="" />
            </div>
            <div id="idShokuzaiCdTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strShokuzaiCd" class="txtCode"></textarea>
                <input type="hidden" id="strShokuzaiCdTemp" aspitignore="true" />
            </div>
            <div id="idShokuzaiCdTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strShokuzaiCdTo" class="txtAlphabet txtNum13 txt_left" maxlength="13" value="" disabled />
            </div>
            <div id="idShokuzaiCdShiteiMethod" class="left">
                <label for="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngShokuzaiCdShiteiMethod"
                     id="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(G_CON_SHITEI_METHOD_VALUE, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngShokuzaiCdShiteiMethod"
                     id="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(G_CON_SHITEI_METHOD_VALUE, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngShokuzaiCdShiteiMethod"
                     id="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(G_CON_SHITEI_METHOD_VALUE, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngShokuzaiCdShiteiMethod"
                     id="lngShokuzaiCdShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(G_CON_SHITEI_METHOD_VALUE, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            食材名称
        </td>
        <td class="cell_field">
            ＊
            <input type="text" id="strShokuzaiName" class="txtName" maxlength="50" value="" />
            ＊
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
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If
'仕入先検索レイヤー用
Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(True)

'--------------------------------------------------
' 詳細入力レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuDetailLayer()

End Sub



Sub asCreateHtml_KensakuDetailLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuDetailLayer()
'*  機能概要    : 詳細入力レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
<div id="divDetailLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">詳細入力</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divDetailLayerMain" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub
%>
