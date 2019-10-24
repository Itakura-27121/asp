<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xIdx
    Dim xWidth
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    xWidth = "330px;"
%><br /><%
Else     
    xWidth = "450px;"
End If %>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:<%cwStr(xWidth)%>">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        
    <tr>
        <td class="cell_header" width="100px" rowspan="2">
            <span>表示年月</span>
        </td>
        <td class="cell_field">
            <select class="size" id="dateDisplayDateFrom_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDisplayDateFrom), NULL) %>
            </select><span>年</span>
            <select class="size" id="dateDisplayDateFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDisplayDateFrom), NULL) %>
            </select><span>月</span>
            <select class="size" id="dateDisplayDateFrom_D" aspitdate="true" style="display:none;">
                <option value="01">1</option>
            </select>
            <span>　～　</span>
        </td>
    </tr>
    <tr>
        
        <td  class="cell_field">
            <select class="size" id="dateDisplayDateTo_Y" aspitdate="true">
                <% Call csMakeNumberList(DatePart("yyyy",apdateDisplayDateTo)-1, DatePart("yyyy",apdateDisplayDateTo)+1, 4, cfYear(apdateDisplayDateTo), NULL) %>
            </select class="size"><span>年</span>
            <select class="size" id="dateDisplayDateTo_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDisplayDateTo), NULL) %>
            </select><span>月</span>
            <select class="size" id="dateDisplayDateTo_D" aspitdate="true" style="display:none;">
                <option value="01">1</option>
            </select>
        </td>

    </tr>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="100px">
            <span>店舗名</span>
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="0" />
            <input type="hidden" class="LayerLeft" value="0" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="lngTenpo" class="sel_100per size">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <% End If %>
    </table>
    <div style="width: 100%;height:30px;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" id="imgReset" class="img_button right" style="margin-top: 10px;"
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


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'SmartPhone
	    Call csCreateTenpoSearchLayerHtml_NoFrame_Param(True)
    Else
    '店舗検索レイヤー用
        Call csCreateTenpoSearchLayerHtml_Param(True)
    End If
End If
%>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%

End Sub

%>