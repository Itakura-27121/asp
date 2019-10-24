<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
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
            表示順
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHyojijun_<% cwStr(P_CON_HYOJIJUN_HACCHUBUNRUI) %>">
                <input type="radio" name="intHyojijun"
                    id="intHyojijun_<% cwStr(P_CON_HYOJIJUN_HACCHUBUNRUI) %>"
                    value="<% cwStr(P_CON_HYOJIJUN_HACCHUBUNRUI) %>"
                    <% cwStr(cfCompareToChecked(apintHyojijun, P_CON_HYOJIJUN_HACCHUBUNRUI)) %>
                    onChange="asChangeHyojijun();" />発注分類優先順位順
            </label>
            <label for="intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>">
                <input type="radio" name="intHyojijun"
                    id="intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>"
                    value="<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>"
                    <% cwStr(cfCompareToChecked(apintHyojijun, P_CON_HYOJIJUN_SHOKUZAI_CODE)) %>
                    onChange="asChangeHyojijun();" />食材コード順
            </label>
            <label for="intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>">
                <input type="radio" name="intHyojijun"
                    id="intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>"
                    value="<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>"
                    <% cwStr(cfCompareToChecked(apintHyojijun, P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU)) %>
                    onChange="asChangeHyojijun();" />食材大分類/中分類順
            </label>
        </td>
    </tr>
    <% If apintBunruiTanaorosiKubun = 1 And apintFcMode <> G_CON_FC_MODE_SVR And apintFcMode <> G_CON_FC_MODE_SEE And apintFcMode <> G_CON_FC_MODE_SER Then %>
    <% Else %>
    <tr id="trShuturyokuTani">
        <td class="cell_header">
            出力単位
        </td>
        <td class="cell_field" colspan="3">
            <div id="divShuturyokuTanni">
            <label for="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>">
                <input type="radio" name="intShuturyokuTanni"
                    id="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"
                    value="<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"
                    <% cwStr(cfCompareToChecked(apintShuturyokuTanni, P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI)) %>
                    onChange="asChangeShuturyokuTanni();" /><p id="divShuturyokuTaniShoku" style="display:inline;">食材単位</p>
            </label>
            <label for="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>">
                <input type="radio" name="intShuturyokuTanni"
                    id="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>"
                    value="<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>"
                    <% cwStr(cfCompareToChecked(apintShuturyokuTanni, P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU)) %>
                    onChange="asChangeShuturyokuTanni();" />発注分類単位
            </label>
            </div>
        </td>
    </tr>
    <%End If%>
    <tr>
        <td class="cell_header">
            基準日
        </td>
        <td class="cell_field">
            <select id="dateKijunDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrdateKijunDate), NULL) %>
            </select><span style="vertical-align:middle;">年</span>
            <select id="dateKijunDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrdateKijunDate), NULL) %>
            </select><span style="vertical-align:middle;">月</span>
            <select id="dateKijunDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apstrdateKijunDate), NULL) %>
            </select><span style="vertical-align:middle;">日</span>
            <span id="dateKijunDate_W" style="vertical-align:middle;">　</span>
            <img name="imgKijunDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
        <td class="cell_header">
            出力設定
        </td>
        <td class="cell_field" style="padding: 3px;">
            <div id="idOutputConf">
            <select id="lngOutputConf" name="lngOutputConf" class="sel_100per" onchange="asChangeOutputConf(this);">
                <option value="<% cwStr(P_CON_OUTPUT_CONF_ENTRY_A) %>" <% cwStr(cfCompareToSelected(1, aplngOutputConf)) %>>記入表A</option>
                <option value="<% cwStr(P_CON_OUTPUT_CONF_ENTRY_B) %>" <% cwStr(cfCompareToSelected(2, aplngOutputConf)) %>>記入表B</option>
                <option value="<% cwStr(P_CON_OUTPUT_CONF_ENTRY_VARCODE_128) %>" <% cwStr(cfCompareToSelected(3, aplngOutputConf)) %>>バーコード(CODE128)</option>
                <option value="<% cwStr(P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN) %>" <% cwStr(cfCompareToSelected(4, aplngOutputConf)) %>>バーコード(JAN)</option>
            </select>
            <input type="hidden" aspitignore="true" id="lngOutputConf_InitValue" value="<% cwStr(aplngOutputConf) %>">
            <input type="hidden" aspitignore="true" id="lngOutputConf_FlagNoSelect" value="0">
            <input type="hidden" aspitignore="true" id="lngOutputConf_IdOutputSelect" value="lngOutputConf">
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            バーコード出力
        </td>
        <td class="cell_field" colspan="3">
            <div id="idVarCode" class="left">
                <label for="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>">
                    <input type="radio" name="intVarCode"
                     id="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>"
                     value="<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>"
                     <% cwStr(cfCompareToChecked(apintVarCode, P_CON_OUTPUT_VARCODE_TENPO)) %>
                     />店舗コード
                </label>
            </div>
            <div id="idVarCode2" class="left">
                <label for="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>">
                    <input type="radio" name="intVarCode"
                     id="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>"
                     value="<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>"
                     <% cwStr(cfCompareToChecked(apintVarCode, P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI)) %>
                     />発注分類コード
                </label>
                <label for="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>">
                    <input type="radio" name="intVarCode"
                     id="intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>"
                     value="<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>"
                     <% cwStr(cfCompareToChecked(apintVarCode, P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI)) %>
                     />店舗コード/発注分類コード
                </label>
            </div>
        </td>
    </tr>
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
	    <tr>
	        <td class="cell_header_search KigyoSearchAreaOpener">
	            企業<% = cfIIf( apintFcMode = G_CON_FC_MODE_SEE , "(R)" , "(E)" ) %>
	            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
	            <input type="hidden" class="LayerTop"  value="100" />
	            <input type="hidden" class="LayerLeft" value="100" />
	        </td>
	        <td class="cell_field" style="padding: 3px;" colspan="3">
	            <select id="lngKigyo" class="sel_100per">
	            </select>
	            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="<% cwStr(aplngKigyoCd) %>">
	            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="0">
	            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
	            <input type="hidden" aspitignore="true" id="lngKigyo_DataFilterKubun" value="1">
	        </td>
	    </tr>
    <% Else %>
    	<input type="hidden" id="lngKigyo" value="<% cwStr(aplngLogonKigyoCd) %>" />
    <% End If %>
    <tr>
        <% If apblnIsTenpo Then %>
            <td class="cell_header">
                店舗名
            </td>
            <td class="cell_field" style="padding:6px;" colspan="<% = cfIIf( apintBumonListExistFlg = 1 ,1,3) %>"><%=apstrLogonTenpoName%></td>
            <input type="hidden" id="intTenpo" value="<% cwStr(apintLogonTenpoCd) %>" />
        <% Else %>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond">
                店舗名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="intTenpo" />
                <input type="hidden" class="LayerTop"  value="100" />
                <input type="hidden" class="LayerLeft" value="100" />
            </td>
            <td id="idCellTenpo" class="cell_field" style="padding: 3px;" colspan="<% cwStr(cfIIf(apintBumonListExistFlg, 1, 3)) %>">
                <select id="intTenpo" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="<% cwStr(apintTenpoCd) %>" />
                <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="0" />
                <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>" />
                <input type="hidden" aspitignore="true" id="intTenpo_IdKigyoSelect" value="lngKigyo" />
                <input type="hidden" aspitignore="true" id="intTenpo_IdTenpoSelect" value="intTenpo" />
                <%If apintFcMode = G_CON_FC_MODE_SVR Then  'SVRﾛｸﾞｲﾝ時もM_在庫ｺﾝﾄﾛｰﾙの値で絞り込み%>
                    <input type="hidden" id="lngKigyo_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
                <%End If %>
            </td>
        <% End If %>
        <% If( apintBumonListExistFlg = 1 )Then %>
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
                <input type="hidden" aspitignore="true" id="intBumon_InitValue"             value="<% cwStr(apintBumonCd) %>" />
                <input type="hidden" aspitignore="true" id="intBumon_DisableAutoLinkage"    value="1" />
                <input type="hidden" aspitignore="true" id="intBumon_FlagNoSelect"          value="<% cwStr(apintBumonFlagNoSelect) %>" />
                <input type="hidden" aspitignore="true" id="intBumon_ValueType"             value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>" />
                <input type="hidden" aspitignore="true" id="intBumon_NoSelectLabelType"     value="0" />
                <input type="hidden" aspitignore="true" id="intBumon_EnableNoConfig"        value="<% cwStr(apintBumonEnableNoConfig) %>" />
                <input type="hidden" aspitignore="true" id="intBumon_NoDataToNoConfig"      value="0" />
                <input type="hidden" aspitignore="true" id="intBumon_OneDataAutoSelected"   value="0" />
                <input type="hidden" aspitignore="true" id="intBumon_BumonKitenDate"        value="<% cwStr(cfFormatDateYMD(DateAdd("d", 1, apstrBumonListEndDay))) %>" />
                <input type="hidden" aspitignore="true" id="intBumon_IdKigyoSelect"         value="lngKigyo" />
                <input type="hidden" aspitignore="true" id="intBumon_IdTenpoSelect"         value="intTenpo" />
            </td>
        <% End If %>
        <input type="hidden" id="hidBumonListExistFlg" value="<% cwStr(apintBumonListExistFlg) %>" />
        <input type="hidden" id="hidlngKigyoCdSvr" value="<% cwStr(aplngKigyoCdSvr) %>" />

    </tr>
    </table>
    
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
            <select id="lngHacchuBunrui" class="sel_100per" multiple size="5">
            </select>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_InitValue"          value="<% cwStr(aplngHacchuBunruiCd) %>" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_DisableAutoLinkage" value="1" />
            <%If apintBunruiTanaorosiKubun = 0 Then%>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_FlagNoSelect"       value="1" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableNotIncluded"  value="1" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableIncludedAny"  value="1" />
            <%End If %>
            <%If apintBunruiTanaorosiKubun = 1 Then%>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_FlagNoSelect"       value="1" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableNotIncluded"  value="1" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableIncludedAny"  value="0" />
            <%End If %>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdKigyoSelect"      value="lngKigyo" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdTenpoSelect"      value="intTenpo" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdBumonSelect"      value="<% cwStr(cfIIf(apintHacchuBunruiBindBumonKubun = 1, "intBumon", "")) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateFrom"        value="<% cwStr(apstrTaisyoFrom) %>" />
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateTo"          value="<% cwStr(apstrTaisyoTo) %>" />
            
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
            <input type="hidden" aspitignore="true" id="intDaiBunrui_InitValue"     value="<% cwStr(apintDaiBunrui) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_IdKigyoSelect" value="lngKigyo">
            <% If( apintFcMode = G_CON_FC_MODE_SVR )Then %>
            	<input type="hidden" aspitignore="true" id="intDaiBunrui_IdTenpoSelect" value="intTenpo">
            <% End If %>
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
            <input type="hidden" aspitignore="true" id="intChuBunrui_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intChuBunrui_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="intChuBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <% If( apintFcMode <> G_CON_FC_MODE_SVR )Then %>
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdKigyoSelect" value="lngKigyo">
            <% End If %>
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdDaiBunrui"   value="intDaiBunrui">
            <% If( apintFcMode = G_CON_FC_MODE_SVR )Then %>
            	<input type="hidden" aspitignore="true" id="intChuBunrui_IdTenpoSelect" value="intTenpo">
            <% End If %>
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
            <br />
            <label for="lngShowHanseihinKubun">
                <input type="checkbox" id="lngShowHanseihinKubun" name="lngShowHanseihinKubun" value="1" <% cwStr(cfIIf(aplngShowHanseihinKubun, "checked", "")) %> />
                帳票に指定条件を表示する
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
            <br />
            <label for="lngShowKeihiKamokuShokuzai">
                <input type="checkbox" id="lngShowKeihiKamokuShokuzai" name="lngShowKeihiKamokuShokuzai" value="1" <% cwStr(cfIIf(aplngShowKeihiKamokuShokuzai, "checked", "")) %> />
                帳票に指定条件を表示する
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
            発注分類未設定<br>食材の表示条件
        </td>
        <td class="cell_field" colspan="3">
            <%If apintTanaorosiRironUseKubun = 1 Then%>
                <div id="divblnShowOnlyZaikoPositive">
                    <label for="blnShowOnlyZaikoPositive">
                        <input type="checkbox" id="blnShowOnlyZaikoPositive" name="blnShowOnlyZaikoPositive" value="1" <% cwStr(cfIIf(apblnShowOnlyZaikoPositive, "checked", "")) %> />
                        理論在庫数＞０の食材を表示
                    </label>
                </div>
            <% ElseIf apintFcMode = G_CON_FC_MODE_SVR Or apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then%>
                <div id="divblnShowOnlyZaikoPositive">
                    <label for="blnShowOnlyZaikoPositive">
                        <input type="checkbox" id="blnShowOnlyZaikoPositive" name="blnShowOnlyZaikoPositive" value="1" <% cwStr(cfIIf(apblnShowOnlyZaikoPositive, "checked", "")) %> />
                        理論在庫数＞０の食材を表示
                    </label>
                </div>
            <% Else %>
                <input type="hidden" id="blnShowOnlyZaikoPositive" value="0" />
            <% End If %>
            <div id="divblnFilterNoUseShokuzai">
                <label for="blnFilterNoUseShokuzai">
                    <input type="checkbox" id="blnFilterNoUseShokuzai" name="blnFilterNoUseShokuzai" value="0" <% cwStr(cfIIf(apblnFilterNoUseShokuzai, "checked", "")) %> />
                    当月を含む過去
                </label>
                <select id="intMonthOfNoUseForFilter" name="intMonthOfNoUseForFilter" class="selNum3">
                    <% Call csMakeNumberList(1, 12, 2, Right("0" & apintMonthOfNoUseForFilter, 2), NULL) %>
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
    <input type="hidden" id="idSelect_Common_TaisyoFrom"        value="<% cwStr(apstrTaisyoFrom) %>" />
    <input type="hidden" id="idSelect_Common_TaisyoTo"          value="<% cwStr(apstrTaisyoTo) %>" />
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
    '--------------------------------------------------
	'企業検索レイヤー
    '--------------------------------------------------
	Call csCreateKigyoSearchLayerHtml_Param(false)
End If

If Not(apblnIsTenpo) Then
    '--------------------------------------------------
    '店舗検索レイヤー用
    '--------------------------------------------------
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

If( apintBumonListExistFlg = 1 )Then
    '--------------------------------------------------
    '部門検索レイヤー用
    '--------------------------------------------------
    Call csCreateBumonSearchLayerHtml_Param(True)
End If

'--------------------------------------------------
'発注分類検索レイヤー用
'--------------------------------------------------
Call csCreateHacchuBunrui_tg_SearchLayerHtml_Param(True)

'--------------------------------------------------
'食材大分類検索レイヤー用
'--------------------------------------------------
Call csCreateDaiBunruiSearchLayerHtml_Param(True)

'--------------------------------------------------
'食材中分類検索レイヤー用
'--------------------------------------------------
Call csCreateChuBunruiSearchLayerHtml_Param(True)

End Sub
%>
