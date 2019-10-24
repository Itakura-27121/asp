<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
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
    <table width="100%" class="tbl_radius tbl_shadow">
    <colgroup>
        <col width="110px">
        <col width="240px">
        <col width="120px">
        <col width="110px">
        <col width="240px">
    </colgroup>
    <tr>
        <td class="cell_header cell_center" colspan="2">
            移行元
        </td>
        <td class="cell_noborder cell_center" rowspan="2"><img class="img_center" src="<%= G_CON_IMG_ICON_ARROW_RIGHT_BIG%>"></td>
        <td class="cell_header cell_center" colspan="2">
            移行先
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            移行元店舗
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="80" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="intTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <input type="hidden" aspitignore="true" id="intTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            移行先店舗
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo2" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="550" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="intTenpo2" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo2_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intTenpo2_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="intTenpo2_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <input type="hidden" aspitignore="true" id="intTenpo2_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    </table>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<%= apintFcMode %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<%= aplngLogonKigyoCd %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<%= apstrLogonUserId %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<%= apintTenpoKbn %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% = "" %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="hidBackflg" value="0" />
    <input type="hidden" id="hidSeniMot" value="default.asp" />
    
    <input type="hidden" id="hidUpdateAndReSearchFlg" value="0" />
    <input type="hidden" id="hidUpdateAndReSearchMsg" value="" />
    <input type="hidden" id="hidUpdateAndReSearch_intKounyuFlg" value="" />
    <input type="hidden" id="hidUpdateAndReSearch_intClaimFlg" value="" />
    <input type="hidden" id="hidUpdateAndReSearch_intBikouFlg" value="" />
    <input type="hidden" id="hidUpdateAndReSearch_intBikou2Flg" value="" />
</div>
<div id="divKensaku_Password" style="margin-top:15px; margin-bottom:20px;">
    <table class="tbl_radius tbl_shadow ">
    <colgroup>
        <col width="481px">
        <col width="75px">
        <col width="160px">
        <col width="114px">
    </colgroup>
    <tr>
        <td></td>
        <td class="cell_header">
            パスワード
        </td>
        <td class="cell_field">
            <input type="password" id="txtPassword" name="txtPassword" style="width:100%" maxlength="16" />
        </td>
        <td class="cell_noborder">
		    <img src="<% = P_CON_IMG_AREA_SELECT %>" name="imgAreaSelect" class="img_button right" style="margin-top: 10px;"
		        alt="地域選択へ" title="地域選択へ" />
        </td>
    </tr>
    </table>
</div>
<input type="hidden" id="hidUpdateCurrentPage_Bfr" value="" >
<input type="hidden" id="hidUpdateCurrentPage_Aft" value="" >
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
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If
%>

<%
End Sub
%>
