<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                案件No(年)
        </td>
        <td class="cell_field" colspan="3">
            <div id="idAnkenKanriCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strAnkenNum_NenFrom" class="txtAlphabet txtNum3" maxlength="2"
                 value="<% cwStr(apstrAnkenNum_NenFrom) %>" />
                <input type="text" id="strAnkenNum_BangoFrom" class="txtAlphabet txtNum5" maxlength="3"
                 value="<% cwStr(apstrAnkenNum_BangoFrom) %>" />
            </div>

            <div id="idPrototypeCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strAnkenNum_NenTo" class="txtAlphabet txtNum3" maxlength="2"
                 value="<% cwStr(apstrAnkenNum_NenTo) %>" disabled />
                <input type="text" id="strAnkenNum_BangoTo" class="txtAlphabet txtNum5" maxlength="3"
                 value="<% cwStr(apstrAnkenNum_BangoTo) %>" disabled />

            </div>
            <div id="idAnkenKanriCodeMethod" class="left">
                <label for="lngAnkenKanriCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngAnkenKanriCodeMethod"
                     id="lngAnkenKanriCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"checked
                     />値指定
                </label>
                <label for="lngAnkenKanriCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngAnkenKanriCodeMethod"
                     id="lngAnkenKanriCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            リリースフェーズ
        </td>
        <td class="cell_field" width="120px">
            <select id="strReleasePhase" class="selNum3">
            <% For xIdx = 0 To UBound(aparrReleasePhase) %>
                <option value="<% cwStr(aparrReleasePhase(xIdx)) %>" <% cwStr(cfCompareToSelected(apstrReleasePhase, aparrReleasePhase(xIdx))) %>><% cwStr(aparrReleasePhase(xIdx)) %></option>
            <% Next %>
            </select>
        <td class="cell_header" width="120px">
            Kintone ID
        </td>
        <td class="cell_field" colspan="3">
            s-
            <input type="text" id="strKintoneID" class="txtNum8" maxlength="4"
             value="<% cwStr(apstrKintoneID) %>" />
        </td>

    </tr>
    <tr>
        <td class="cell_header" width="120px">
                案件名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strAnkenName" class="txtName" maxlength="100"
             value="<% cwStr(apstrAnkenName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                担当者名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strTantoName" class="txtName2" maxlength="20"
             value="<% cwStr(apstrTantoName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                リリース状況
        </td>
        <td class="cell_field" id="idReleaseCheckbox" colspan="3">
            <label for="blnKaihatuOnly">
                <input type="checkbox" id="blnKaihatuOnly" value="1" checked/>開発中
            </label>
            <label for="blnKetugouOnly">
                <input type="checkbox" id="blnKetugouOnly" value="1" />結合ﾘﾘｰｽ済
            </label>
            <label for="blnTestOnly">
                <input type="checkbox" id="blnTestOnly" value="1" />ﾃｽﾄﾘﾘｰｽ済
            </label>
            <label for="blnHonbanOnly">
                <input type="checkbox" id="blnHonbanOnly" value="1" />本番ﾘﾘｰｽ済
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

'--------------------------------------------------
' 案件明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>

<%
'--------------------------------------------------
' 案件レイヤ部
'--------------------------------------------------
%>
<div id="divInsertLayer" class="PopupWrapper">
    <%Call asCreateHtml_KensakuInsertLayer()%>
</div>

<%
'--------------------------------------------------
' 案件設定レイヤ部
'--------------------------------------------------
%>
<div id="divSetteiLayer" class="PopupWrapper">
</div>
<%
End Sub
%>




