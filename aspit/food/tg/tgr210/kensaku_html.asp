<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 16.2.16  №15_084 棚卸一覧表の表示順項目の並び順変更 by 高木
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:670px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="140px">
        <col width="200px">
        <col width="110px">
        <col width="200px">
    </colgroup>
    <tr>
        <td class="cell_header">
            棚卸実施日
        </td>
        <td class="cell_field" colspan="3">
            <select id="selTanaoroshiDate" onChange="asChangeTanaoroshiJisshibi();">
                <% Call asMakeDateListTanaoroshiJisshibi() %>
            </select>
            <span style="padding-left:20px;vertical-align:middle;">【日付指定】</span>
            <% If Not apblnIsAspit Then %>
	            <select id="dateTanaoroshiDate_Y" aspitdate="true">
	                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrdateTanaoroshiDate), NULL) %>
	            </select><span style="vertical-align:middle;">年</span>
	        <% Else %>
	            <input type="text" class="txtNum5" id="dateTanaoroshiDate_Y" aspitdate="true" value="<% = cfYear(apstrdateTanaoroshiDate) %>" maxlength="4" />年
	        <% End If %>
            <select id="dateTanaoroshiDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrdateTanaoroshiDate), NULL) %>
            </select><span style="vertical-align:middle;">月</span>
            <select id="dateTanaoroshiDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apstrdateTanaoroshiDate), NULL) %>
            </select><span style="vertical-align:middle;">日</span>
            <span id="dateTanaoroshiDate_W" style="vertical-align:middle;">　</span>
            <img name="imgTanaoroshiDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            <img name="imgTanaoroshiDate_Calender_disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender" />
        </td>
    </tr>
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
    <tr>
        <td class="cell_header">
            出力単位
        </td>
        <td class="cell_field" colspan="3">
        	<% If Not apblnIsTenpo Then %>
                <label for="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>">
                    <input type="radio" name="intShuturyokuTanni"
                        id="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>"
                        value="<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>"
                        <% cwStr(cfCompareToChecked(apintShuturyokuTanni, P_CON_SHUTURYOKU_TANNI_KIGYO)) %>
                        onChange="asChangeShuturyokuTanni();" />企業単位
                </label>
            <% End If %>
            <label for="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>">
                <input type="radio" name="intShuturyokuTanni"
                    id="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"
                    value="<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"
                    <% cwStr(cfCompareToChecked(apintShuturyokuTanni, P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI)) %>
                    onChange="asChangeShuturyokuTanni();" />店舗単位(食材単位)
            </label>
            <label for="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>">
                <input type="radio" name="intShuturyokuTanni"
                    id="intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>"
                    value="<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>"
                    <% cwStr(cfCompareToChecked(apintShuturyokuTanni, P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU)) %>
                    onChange="asChangeShuturyokuTanni();" />店舗単位(発注分類単位)
            </label>
        </td>
    </tr>
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
	    <tr>
	        <td class="cell_header_search KigyoSearchAreaOpener">
	            企業名<% = cfIIf( apintFcMode = G_CON_FC_MODE_SEE , "(R)" , "(E)" ) %>
	            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
	            <input type="hidden" class="LayerTop"  value="" />
	            <input type="hidden" class="LayerLeft" value="350" />
	        </td>
	        <td class="cell_field" style="padding: 3px;" colspan="3">
	            <select id="lngKigyo" class="sel_100per">
	            </select>
	            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"       value="0">
	            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect"    value="1">
	            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"       value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
	            <input type="hidden" aspitignore="true" id="lngKigyo_DataFilterKubun" value="<% cwStr(G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION) %>">
	        </td>
	    </tr>
    <% Else %>
    	<input type="hidden" id="lngKigyo" value="0" />
    <% End If %>
    <tr>
    <% If Not apblnIsTenpo Then %>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" id="tdTenpoSearch">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="<% = cfIIf( apintBumonListExistFlg = 1 ,1,3) %>">
            <select id="intTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="intTenpo_IdKigyoSelect" value="lngKigyo">
            <%If apintFcMode = G_CON_FC_MODE_SVR Then  'SVRﾛｸﾞｲﾝ時もM_在庫ｺﾝﾄﾛｰﾙの値で絞り込み%>
                <input type="hidden" id="lngKigyo_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
            <%End If %>
        </td>
    <% Else %>
        <td class="cell_header">店舗名</td>
        <td class="cell_field" style="padding:6px;" colspan="<% = cfIIf( apintBumonListExistFlg = 1 ,1,3) %>"><%=apstrLogonTenpoName%></td>
        <input type="hidden" id="intTenpo" value="<% cwStr(apintLogonTenpoCd) %>" />
    <% End If %>
    <% If( apintBumonListExistFlg = 1 )Then %>
        <td class="cell_header_search BumonSearchAreaOpener" id="tdBumonSearch">
            部門名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intBumon" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="intBumon" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intBumon_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intBumon_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="intBumon_EnableNoConfig"  value="1">
            <input type="hidden" aspitignore="true" id="intBumon_DisableAutoLinkage" value="1" >
            <input type="hidden" aspitignore="true" id="intBumon_ValueType"     value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intBumon_IdTenpoSelect" value="intTenpo">
            <input type="hidden" aspitignore="true" id="intBumon_BumonKitenDate" value="<% = apstrZaikoShimeYMDfrom %>" >
        </td>
    <% End If %>
    <input type="hidden" id="hidBumonListExistFlg" value="<% cwStr(apintBumonListExistFlg) %>" />
    </tr>
    <tr>
        <td class="cell_header_search HacchuBunrui_tg_SearchAreaOpener" id="tdHacchuBunruiSearch">
            発注分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngHacchuBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngHacchuBunrui" class="sel_100per" multiple size="5">
            </select>
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_FlagNoSelect" value="2">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_EnableNotIncluded" value="1">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdTenpoSelect" value="intTenpo">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_IdBumonSelect" value="<% cwStr(cfIIf(apintHacchuBunruiBumonRendoFlg = 1, "intBumon", "")) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_DisableAutoLinkage" value="1" >
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_ValueType"    value="<% cwStr(G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateFrom"  value="<% cwStr(apstrZaikoShimeYMDfrom) %>">
            <input type="hidden" aspitignore="true" id="lngHacchuBunrui_UseDateTo"  value="<% cwStr(apstrZaikoShimeYMDfrom_Next2) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search DaiBunruiSearchAreaOpener" id="tdDaiBunruiSearch">
            食材大分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intDaiBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" >
            <select id="intDaiBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intDaiBunrui_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_IdKigyoSelect" value="lngKigyo">
            <input type="hidden" aspitignore="true" id="intDaiBunrui_IdTenpoSelect" value="intTenpo">
        </td>
        <td class="cell_header_search ChuBunruiSearchAreaOpener" id="tdChuBunruiSearch">
            食材中分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intChuBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" >
            <select id="intChuBunrui" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intChuBunrui_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intChuBunrui_FlagNoSelect"  value="2">
            <input type="hidden" aspitignore="true" id="intChuBunrui_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdDaiBunrui" value="intDaiBunrui">
            <input type="hidden" aspitignore="true" id="intChuBunrui_IdTenpoSelect" value="intTenpo">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            実棚表示区分
        </td>
        <td class="cell_field" colspan="3">
            <label for="intJittanaHyojiKubun_<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_NO) %>">
                <input type="radio" name="intJittanaHyojiKubun"
                    id="intJittanaHyojiKubun_<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_NO) %>"
                    value="<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_NO) %>"
                    <% cwStr(cfCompareToChecked(apintJittanaHyojiKubun, P_CON_JITTANA_HYOJI_KUBUN_NO)) %>
                    />「棚卸数=0」の食材を表示しない
            </label>
            <label for="intJittanaHyojiKubun_<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_YES) %>">
                <input type="radio" name="intJittanaHyojiKubun"
                    id="intJittanaHyojiKubun_<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_YES) %>"
                    value="<% cwStr(P_CON_JITTANA_HYOJI_KUBUN_YES) %>"
                    <% cwStr(cfCompareToChecked(apintJittanaHyojiKubun, P_CON_JITTANA_HYOJI_KUBUN_YES)) %>
                    />「棚卸数=0」の食材を表示する
            </label>
        </td>
    </tr>
    <% If( apintJittanaMinyuryokuHyojiControlFlg = 1 )Then %>
    <tr>
        <td class="cell_header">
            実棚未入力表示区分
        </td>
        <td class="cell_field" colspan="3">
            <label for="intJittanaMinyuryokuHyojiKubun_<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO) %>">
                <input type="radio" name="intJittanaMinyuryokuHyojiKubun"
                    id="intJittanaMinyuryokuHyojiKubun_<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO) %>"
                    value="<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO) %>"
                    <% cwStr(cfCompareToChecked(apintJittanaMinyuryokuHyojiKubun, P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO)) %>
                    />表示しない
            </label>
            <label for="intJittanaMinyuryokuHyojiKubun_<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES) %>">
                <input type="radio" name="intJittanaMinyuryokuHyojiKubun"
                    id="intJittanaMinyuryokuHyojiKubun_<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES) %>"
                    value="<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES) %>"
                    <% cwStr(cfCompareToChecked(apintJittanaMinyuryokuHyojiKubun, P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES)) %>
                    />表示する(理論値で表示)
            </label>
        </td>
    </tr>
    <% Else %>
        <input type="hidden" name="intJittanaMinyuryokuHyojiKubun" value="<% cwStr(P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO) %>">
    <% End If %>
    </table>
    <div style="width: 100%;height:35px;" >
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
    
    <%'帳票設定項目 %>
    <input type="hidden" id="hidPage" />
    <input type="hidden" id="hidDate" />
    <input type="hidden" id="hidTime" />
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
	'企業検索レイヤー
	csCreateKigyoSearchLayerHtml_Param(False)
End If

If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

If( apintBumonListExistFlg = 1 )Then
    '部門検索レイヤー用
    Call csCreateBumonSearchLayerHtml_Param(False)
End If

'発注分類検索レイヤー用
Call csCreateHacchuBunrui_tg_SearchLayerHtml_Param(False)

'食材大分類検索レイヤー用
Call csCreateDaiBunruiSearchLayerHtml_Param(False)

'食材中分類検索レイヤー用
Call csCreateChuBunruiSearchLayerHtml_Param(False)

End Sub
%>
