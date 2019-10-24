<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:700px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" width="120px">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td class="cell_header" width="120px">
            表示順
        </td>
        <td class="cell_field" width="340px">
            <label for="lngHyojijun_<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_DESC) %>">
                <input type="radio" name="lngHyojijun"
                    id="lngHyojijun_<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_DESC) %>"
                    value="<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_DESC) %>"
                    <% cwStr(cfCompareToChecked(aplngHyojijun, P_CON_HYOJIJUN_TORIKOMI_DATE_DESC)) %>
                    /><span class="middle">取込完了日時降順</span>
            </label>
            <label for="lngHyojijun_<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_ASC) %>">
                <input type="radio" name="lngHyojijun"
                    id="lngHyojijun_<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_ASC) %>"
                    value="<% cwStr(P_CON_HYOJIJUN_TORIKOMI_DATE_ASC) %>"
                    <% cwStr(cfCompareToChecked(aplngHyojijun, P_CON_HYOJIJUN_TORIKOMI_DATE_ASC)) %>
                    /><span class="middle">取込完了日時昇順</span>
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px" rowspan="2">
            発注日
        </td>
        <td class="cell_field" colspan="3">
            <div id="idHacchuDateShiteiMethod">
                <label for="lngHacchuDateShiteiMethod_<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU) %>">
                    <input type="radio" name="lngHacchuDateShiteiMethod"
                        id="lngHacchuDateShiteiMethod_<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU) %>"
                        value="<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU) %>"
                        <% cwStr(cfCompareToChecked(aplngHacchuDateShiteiMethod, P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU)) %>
                        /><span class="middle">単日指定</span>
                </label>
                <label for="lngHacchuDateShiteiMethod_<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI) %>">
                    <input type="radio" name="lngHacchuDateShiteiMethod"
                        id="lngHacchuDateShiteiMethod_<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI) %>"
                        value="<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI) %>"
                        <% cwStr(cfCompareToChecked(aplngHacchuDateShiteiMethod, P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI)) %>
                        /><span class="middle">範囲指定</span>
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="3">
            <% If Not apblnIsAspit Then %>
            <select id="dateHacchuDateFrom_Y" name="dateHacchuDateFrom" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateHacchuDateFrom), NULL) %>
            </select>
            <% Else %>
            <input type="text" id="dateHacchuDateFrom_Y" name="dateHacchuDateFrom" class="txtNum4" maxlength="4" aspitdate="true" value="<% cwStr(cfYear(apdateHacchuDateFrom)) %>" />
            <% End If %>
            <span class="middle">年</span>
            <select id="dateHacchuDateFrom_M" name="dateHacchuDateFrom"  aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateHacchuDateFrom), NULL) %>
            </select><span class="middle">月</span>
            <select id="dateHacchuDateFrom_D" name="dateHacchuDateFrom" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateHacchuDateFrom), NULL) %>
            </select><span class="middle">日</span>
            <span id="dateHacchuDateFrom_W" class="middle">　</span>
            <img name="imgHacchuDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            <span class="middle">　～　</span>
            <% If Not apblnIsAspit Then %>
            <select id="dateHacchuDateTo_Y" name="dateHacchuDateTo" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateHacchuDateTo), NULL) %>
            </select>
            <% Else %>
            <input type="text" id="dateHacchuDateTo_Y" name="dateHacchuDateTo" class="txtNum4" maxlength="4" aspitdate="true" value="<% cwStr(cfYear(apdateHacchuDateTo)) %>" />
            <% End If %>
            <span class="middle">年</span>
            <select id="dateHacchuDateTo_M" name="dateHacchuDateTo" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateHacchuDateTo), NULL) %>
            </select><span class="middle">月</span>
            <select id="dateHacchuDateTo_D" name="dateHacchuDateTo" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateHacchuDateTo), NULL) %>
            </select><span class="middle">日</span>
            <span id="dateHacchuDateTo_W" class="middle">　</span>
            <img name="imgHacchuDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strTenpoCdCsv" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="strTenpoCdCsv" class="sel_100per" multiple size="5">
            </select>
            <input type="hidden" aspitignore="true" id="strTenpoCdCsv_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="strTenpoCdCsv_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="strTenpoCdCsv_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="strTenpoCdCsv_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <% End If %>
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

<%'ファイルダウンロード用フォーム%>
<form name="frmFileDownload" id="frmFileDownload" action="kensaku_download.asp" method="post">
	<input type="hidden" name="hidFileDownload_LogName" 		id="hidFileDownload_LogName"   value>
	<input type="hidden" name="hidFileDownload_ShoriID" 		id="hidFileDownload_ShoriID" 	 value>
	<input type="hidden" name="hidFileDownload_FileKubun" 	    id="hidFileDownload_FileKubun"    value>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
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
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

End Sub
%>
