<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.24  No.268 生産計画発注リスト出力条件の追加 by 川上
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:<% cwStr(cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), 660, 620)) %>px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="table-layout: fixed;">
    <% If Not(apblnIsTenpo) Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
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
            生産計画対象期間
        </td>
        <td class="cell_field">
            <select id="dateRangeDateFrom_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateRangeDateFrom), NULL) %>
            </select>年
            <select id="dateRangeDateFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateRangeDateFrom), NULL) %>
            </select>月
            <select id="dateRangeDateFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateRangeDateFrom), NULL) %>
            </select>日
            <span id="dateRangeDateFrom_W">　</span>
            <img name="imgRangeDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　から　
            <select id="lngRangeDateDays">
                <% Call csMakeNumberList(1, 7, 1, aplngRangeDateDays, NULL) %>
            </select>日間
            [<span id="idRangeDateTo"></span>]
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            出力対象
        </td>
        <td class="cell_field" width="200px">
            <label for="strPdfType_<% cwStr(P_CON_PDF_TYPE_KIJI_LIST) %>">
                <input type="radio" name="strPdfType"
                 id="strPdfType_<% cwStr(P_CON_PDF_TYPE_KIJI_LIST) %>"
                 value="<% cwStr(P_CON_PDF_TYPE_KIJI_LIST) %>"
                 <% cwStr(cfCompareToChecked(apstrPdfType, P_CON_PDF_TYPE_KIJI_LIST)) %>
                 />生地発注リスト
            </label>
            <label for="strPdfType_<% cwStr(P_CON_PDF_TYPE_MOCHIKOMI_LIST) %>">
                <input type="radio" name="strPdfType"
                 id="strPdfType_<% cwStr(P_CON_PDF_TYPE_MOCHIKOMI_LIST) %>"
                 value="<% cwStr(P_CON_PDF_TYPE_MOCHIKOMI_LIST) %>"
                 <% cwStr(cfCompareToChecked(apstrPdfType, P_CON_PDF_TYPE_MOCHIKOMI_LIST)) %>
                 />焼成パン持込みリスト
            </label>
            <label for="strPdfType_<% cwStr(P_CON_PDF_TYPE_SHOKUZAI_LIST) %>">
                <input type="radio" name="strPdfType"
                 id="strPdfType_<% cwStr(P_CON_PDF_TYPE_SHOKUZAI_LIST) %>"
                 value="<% cwStr(P_CON_PDF_TYPE_SHOKUZAI_LIST) %>"
                 <% cwStr(cfCompareToChecked(apstrPdfType, P_CON_PDF_TYPE_SHOKUZAI_LIST)) %>
                 />食材発注リスト
            </label>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
<%'見た目調整'
If cfEqDeviceType(G_CON_DEVICE_TABLET) Then Response.Write "<br><br>"
%>
    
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
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

End Sub
%>
