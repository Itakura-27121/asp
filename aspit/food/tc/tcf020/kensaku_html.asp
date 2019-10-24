<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:500px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <% If Not apblnIsTenpo Then %>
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
            対象日付
        </td>
        <td class="cell_field">
            <select id="dateTargetDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDate), NULL) %>
            </select>年
            <select id="dateTargetDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDate), NULL) %>
            </select>月
            <select id="dateTargetDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDate), NULL) %>
            </select>日
            <span id="dateTargetDate_W">　</span>
            <img name="imgTargetDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            ﾒﾆｭｰ表示件数
        </td>
        <td class="cell_field" width="200px">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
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

End Sub
%>
