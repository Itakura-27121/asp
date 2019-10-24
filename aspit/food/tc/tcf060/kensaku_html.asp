<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            対象データ
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU) %>" id="lblDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU) %>" name="rdoDataKubun" id="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU) %>" 
                    <% cwStr(cfCompareToChecked(P_CON_KBN_DATA_SEISAN_KEIKAKU,aplngDataKbn))%>>
                生産計画データ
		    </label>
		    <label for="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_JISSEKI) %>" id="lblDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_JISSEKI) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_DATA_SEISAN_JISSEKI) %>" name="rdoDataKubun" id="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_JISSEKI) %>" 
                    <% cwStr(cfCompareToChecked(P_CON_KBN_DATA_SEISAN_JISSEKI,aplngDataKbn))%>>
                生産実績データ
		    </label>
		    <label for="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI) %>" id="lblDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI) %>" name="rdoDataKubun" id="rdoDataKubun_<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI) %>" 
                    <% cwStr(cfCompareToChecked(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI,aplngDataKbn))%>>
                生産計画・実績データ
		    </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCF060_DLFileName')">
                DLファイル名
            </span>
        </td>
        <td class="cell_field" colspan="3">
            <input type="text" id="idDLFileName" name="idDLFileName" style="width:300px;" maxlength="50" value="<% cwStr(apstrDLFileName) %>"/>.cab
            （<span id="idDefaultFileName" name="idDefaultFileName">生産計画データ</span><span id="idExtension">.cab</span>）
        </td>
    </tr>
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
            <span id="idShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>"><%'月度設定/単日設定%></span>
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
    <tr>
        <td class="cell_header" width="120px">
            表示単位
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_HIDUKE) %>" id="lblHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_HIDUKE) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_HYOJI_TANNI_HIDUKE) %>" name="rdoHyojiTanniKubun" id="rdoHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_HIDUKE) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_HYOJI_TANNI_HIDUKE,aplngHyojiTanniKbn))%>>
                日付単位で表示する
		    </label>
		    <label for="rdoHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_KIKAN) %>" id="lblHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_KIKAN) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_HYOJI_TANNI_KIKAN) %>" name="rdoHyojiTanniKubun" id="rdoHyojiTanniKubun_<% cwStr(P_CON_KBN_HYOJI_TANNI_KIKAN) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_HYOJI_TANNI_KIKAN,aplngHyojiTanniKbn))%>>
                対象期間で集計して表示する
		    </label>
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
            <select id="lngChiku" name="lngChiku" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngChiku_InitValue"     value="<% cwStr(aplngSelectChikuCd) %>">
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
            <select id="lngGyotai" name="lngGyotai" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngGyotai_InitValue"     value="<% cwStr(aplngSelectGyotaiCd) %>">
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
            <select id="lngTenpo" name="lngTenpo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="<% cwStr(apstrSelectTenpoCdCsv) %>">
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
            <select id="lngMenuGroup" name="lngMenuGroup" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngMenuGroup_InitValue"     value="<% cwStr(aplngSelectMenuGroupCd) %>">
            <input type="hidden" aspitignore="true" id="lngMenuGroup_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngMenuGroup_ValueType"     value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニュー部門
        </td>
        <td class="cell_field">
            <select id="lngMenuBumon" name="lngMenuBumon" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngMenuBumon_InitValue"     value="<% cwStr(aplngSelectMenuBumonCd) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_GyotaiTenpoKubun"  value="<% cwStr(cfIIf(apblnIsTenpo,3,0)) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_ValueType"     value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_IdMenuGroup"     value="lngMenuGroup">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            生地名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strKijiName" name="strKijiName" class="txtName" maxlength="50" value="<% cwStr(apstrKijiName) %>"/>
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニューコード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idMenuCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strMenuCodeFrom" name="strMenuCodeFrom" class="txtAlphabet txtNum14" maxlength="14" value="<% cwStr(apstrMenuCodeFrom) %>"/>
            </div>
            <div id="idMenuCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strMenuCode" name="strMenuCode" class="txtCode"><% cwStr(apstrMenuCode) %></textarea>
                <input type="hidden" id="strMenuCodeTemp" />
            </div>
            <div id="idMenuCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strMenuCodeTo" name="strMenuCodeTo" class="txtAlphabet txtNum14" maxlength="14" value="<% cwStr(apstrMenuCodeTo) %>" disabled />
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
            <input type="text" id="strMenuName" name="strMenuName" class="txtName" maxlength="50" value="<% cwStr(apstrMenuName) %>"/>
            ＊
        </td>
    </tr>

    <tr>
        <td class="cell_header" width="120px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCF060_HyojiJun')">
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
		    <label for="rdoSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>" id="lblSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_ASC) %>" name="rdoSortJun" id="rdoSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_ASC,aplngSortKbn))%>>昇順
		    </label>
		    <label for="rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC)%>" id="lblSortJun_<% cwStr(P_CON_KBN_SORT_DESC) %>">
		    <input type="radio" value="<% cwStr(P_CON_KBN_SORT_DESC) %>" name="rdoSortJun" id="rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC) %>" <% cwStr(cfCompareToChecked(P_CON_KBN_SORT_DESC,aplngSortKbn))%>>降順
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
    <input type="hidden" id="idSelect_Common_KitenDay"          name="idSelect_Common_KitenDay" value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <input type="hidden" id="idKessanDay" name="idKessanDay" value="<% cwStr(aplngKessanDay) %>" />
    <input type="hidden" id="idGatsudoFlg" name="idGatsudoFlg" value="<% cwStr(aplngGatsudoFlg) %>" />
    <input type="hidden" id="hidShoriMode" name="hidShoriMode"  />
    <input type="hidden" id="hidDefaultFileName" name="hidDefaultFileName" />
    <input type="hidden" id="hidDLTargetDate" name="hidDLTargetDate" />
    <input type="hidden" id="hidRangeDateFrom" name="hidRangeDateFrom" />
    <input type="hidden" id="hidRangeDateTo" name="hidRangeDateTo" />
    <input type="hidden" id="hidDataKbnName" name="hidDataKbnName" />
    <input type="hidden" id="hidHyojiTanniKbnName" name="hidHyojiTanniKbnName" />
    <input type="hidden" id="hidChiku" name="hidChiku"/>
    <input type="hidden" id="hidGyotai" name="hidGyotai"/>
    <input type="hidden" id="hidTenpo" name="hidTenpo"/>
    <input type="hidden" id="hidMenuGroup" name="hidMenuGroup"/>
    <input type="hidden" id="hidMenuBumon" name="hidMenuBumon"/>
    <input type="hidden" id="hidKijiName" name="hidKijiName"/>
    <input type="hidden" id="hidMenuCode" name="hidMenuCode"/>
    <input type="hidden" id="hidMenuName" name="hidMenuName"/>
    <input type="hidden" id="hidHyojiJunName" name="hidHyojiJunName"/>
    <input type="hidden" id="hidSortJunName" name="hidSortJunName"/>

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
