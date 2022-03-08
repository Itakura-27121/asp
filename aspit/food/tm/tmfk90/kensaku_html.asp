<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'*              : Rev 22.2.22 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:550px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">

    <tr>
        <td class="cell_header" width="120px">
            表示件数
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
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" class="img_button TenpoSearchAreaOpener"  width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="lngTenpo" class="sel_100per" multiple size="4">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            備考
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strBiko" class="txtName" maxlength="50"
             value="<% cwStr(apstrBiko) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            設定
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ZUMI) %>">
                <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ZUMI) %>" name="lngSetteiUmu" 
                    value="<% cwStr(P_CON_SETTEI_ZUMI) %>" checked />設定済
            </label>
            <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_MISETTEI) %>">
                <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_MISETTEI) %>" name="lngSetteiUmu" 
                    value="<% cwStr(P_CON_SETTEI_MISETTEI) %>"  />未設定
            </label>
            <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ALL) %>">
                <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ALL) %>" name="lngSetteiUmu"
                    value="<% cwStr(P_CON_SETTEI_ALL) %>"  />全て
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

'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuInsertLayer()

End Sub



Sub asCreateHtml_KensakuInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuInsertLayer()
'*  機能概要    : 新規登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" onclick="//if (!confirm(MSG_COMF010)) {return false}" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3" id="divTitleBikoRegist">備考設定</div>
            <div class="divTitleBox3" id="divTitleBikoRegistCopy">備考設定（複写登録）</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; text-align:center; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
        <select id="lngTenpoCopy" class="sel_100per" >
        </select>
        <input type="hidden" aspitignore="true" id="lngTenpoCopy_InitValue"     value="0">
        <input type="hidden" aspitignore="true" id="lngTenpoCopy_FlagNoSelect"  value="0">
        <input type="hidden" aspitignore="true" id="lngTenpoCopy_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        <input type="hidden" aspitignore="true" id="lngTenpoCopy_IdKigyoSelect" value="">
    
    </div>
</div>

<%
End Sub
%>
