<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:820px">
    <table width="100%">
    <tr><td>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px" rowspan="3">
            対象期間
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoKikanKubun_<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>" id="lblKikanKbn_<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>" name="rdoKikanKubun" id="rdoKikanKubun_<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_KIKAN_GATSUDO,aplngKikanKbn))%>>月度
		    </label>
		    <label for="rdoKikanKubun_<% cwStr(P_CON_KBN_KIKAN_HIDUKE) %>" id="lblKikanKbn_<% cwStr(P_CON_KBN_KIKAN_HIDUKE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_KIKAN_HIDUKE) %>" name="rdoKikanKubun" id="rdoKikanKubun_<% cwStr(P_CON_KBN_KIKAN_HIDUKE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_KIKAN_HIDUKE,aplngKikanKbn))%>>日付
		    </label>
        </td>
    </tr>
    <tr >
        <td class="cell_field" colspan="3">
		    <label for="rdoShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>" id="lblShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>" name="rdoShiteiKubun" id="rdoShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SHITEI_SINGLE,aplngShiteiKbn))%>>
            <span id="idShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>">月度設定<%'月度設定/単日設定%></span>
		    </label>
		    <label for="rdoShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_RANGE) %>" id="lblShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_RANGE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SHITEI_RANGE) %>" name="rdoShiteiKubun" id="rdoShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_RANGE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SHITEI_RANGE,aplngShiteiKbn))%>>
            <span id="idShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_RANGE) %>">範囲指定</span>
		    </label>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="3">
            <select id="dateRangeDateFrom_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateRangeDateFrom), NULL) %>
            </select><span id="idDateFrom_Y">年</span>
            <select id="dateRangeDateFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateRangeDateFrom), NULL) %>
            </select><span id="idDateFrom_M">月</span>
            <select id="dateRangeDateFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateRangeDateFrom), NULL) %>
            </select><span id="idDateFrom_D">日</span>
            <span id="dateRangeDateFrom_W">　</span>
            <img name="imgRangeDateFrom_Calender" id="imgRangeDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　～
            <select id="dateRangeDateTo_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateRangeDateTo), NULL) %>
            </select><span id="idDateTo_Y">年</span>
            <select id="dateRangeDateTo_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateRangeDateTo), NULL) %>
            </select><span id="idDateTo_M">月</span>
            <select id="dateRangeDateTo_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateRangeDateTo), NULL) %>
            </select><span id="idDateTo_D">日</span>
            <span id="dateRangeDateTo_W">　</span>
            <img name="imgRangeDateTo_Calender" id="imgRangeDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />       　

        </td>
    </tr>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search ChikuSearchAreaOpenerSecond" width="120px">
            地区名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngChiku" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngChiku" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngChiku_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngChiku_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngChiku_ValueType"     value="<% cwStr(G_CON_CHIKU_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search GyotaiSearchAreaOpenerSecond" width="120px">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngGyotai" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngGyotai_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngGyotai_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngGyotai_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngTenpo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdGyotaiSelect"value="lngGyotai" />
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            メニューグループ
        </td>
        <td class="cell_field">
            <select id="lngMenuGroup" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngMenuGroup_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngMenuGroup_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngMenuGroup_ValueType"     value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニュー部門
        </td>
        <td class="cell_field">
            <select id="lngMenuBumon" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngMenuBumon_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_GyotaiTenpoKubun"  value="<% cwStr(cfIIf(apblnIsTenpo,3,0)) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_ValueType"     value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_IdMenuGroup"     value="lngMenuGroup">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            生地名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strKijiName" class="txtName" maxlength="50"/>
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニューコード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idMenuCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strMenuCodeFrom" class="txtAlphabet txtNum14" maxlength="14" />
            </div>
            <div id="idMenuCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strMenuCode" class="txtCode"></textarea>
                <input type="hidden" id="strMenuCodeTemp" />
            </div>
            <div id="idMenuCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strMenuCodeTo" class="txtAlphabet txtNum14" maxlength="14" disabled />
            </div>
            <div id="idMenuCodeShiteiMethod" class="left">
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニュー名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strMenuName" class="txtName" maxlength="50" />
            ＊
        </td>
    </tr>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header" width="120px">
            出力内容
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_TENPO_MEISAI) %>" id="lblOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_TENPO_MEISAI) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_OUTPUT_TENPO_MEISAI) %>" name="rdoOutputKubun" id="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_TENPO_MEISAI) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_OUTPUT_TENPO_MEISAI,aplngOutputKbn))%>>店舗明細
		    </label>
		    <label for="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_SUM) %>" id="lblOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_SUM) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_OUTPUT_SUM) %>" name="rdoOutputKubun" id="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_SUM) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_OUTPUT_SUM,aplngOutputKbn))%>>総合計
		    </label>
		    <label for="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_ALL) %>" id="lblOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_ALL) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_OUTPUT_ALL) %>" name="rdoOutputKubun" id="rdoOutputKubun_<% cwStr(P_CON_KBN_OUTPUT_ALL) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_OUTPUT_ALL,aplngOutputKbn))%>>店舗明細＋総合計
		    </label>
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_HyojiJun')">
                表示順
            </span>
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_KIJI) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_KIJI) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_KIJI) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_KIJI) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_KIJI,aplngHyojiKbn))%>>生地・分類順
		    </label>
		    <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_MENUCODE) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_MENUCODE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_MENUCODE) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_MENUCODE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_MENUCODE,aplngHyojiKbn))%>>メニューコード順
		    </label>
		    <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_TENPO) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_TENPO) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_TENPO) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_TENPO) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_TENPO,aplngHyojiKbn))%>>店舗生産数量順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_SELL) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_SELL,aplngHyojiKbn))%>>販売数量順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SEND) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_SEND) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_SEND) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SEND) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_SEND,aplngHyojiKbn))%>>持出し数量順
		    </label>
            <br />
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_RECEIVE) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_RECEIVE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_RECEIVE) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_RECEIVE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_RECEIVE,aplngHyojiKbn))%>>持込み数量順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_KINGAKU) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_KINGAKU) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_GENKA_KINGAKU) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_KINGAKU) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_GENKA_KINGAKU,aplngHyojiKbn))%>>原価金額順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_RATE) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_RATE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_GENKA_RATE) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_GENKA_RATE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_GENKA_RATE,aplngHyojiKbn))%>>原価率順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_LOSS_KINGAKU,aplngHyojiKbn))%>>ロス金額順
		    </label>
            <label for="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>" id="lblHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>" name="rdoHyojiJun" id="rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_LOSS_AMOUNT,aplngHyojiKbn))%>>ロス数量順
		    </label>
        </td>

    </tr>
    <tr>
        <td class="cell_header" width="120px">
            ソート順
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>" id="lblSortKbn_<% cwStr(P_CON_KBN_SORT_ASC) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_ASC) %>" name="rdoSortJun" id="rdoSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_ASC,aplngSortKbn))%>>昇順
		    </label>
		    <label for="rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC)%>" id="lblSortKbn_<% cwStr(P_CON_KBN_SORT_DESC) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_DESC) %>" name="rdoSortJun" id="rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_DESC,aplngSortKbn))%>>降順
		    </label>
        </td>
    </tr>
    </table>
    </td></tr>
    <tr><td>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    </td></tr>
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
    <input type="hidden" id="idKessanDay" value="<% cwStr(aplngKessanDay) %>" />
    <input type="hidden" id="idGatsudoFlg" value="<% cwStr(aplngGatsudoFlg) %>" />
</div>

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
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
If Not(apblnIsTenpo) Then
    '地区検索レイヤー用
    Call csCreateChikuSearchLayerHtml_Param(True)
    '業態検索レイヤー用
    Call csCreateGyotaiSearchLayerHtml_Param(True)
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

End Sub

%>
