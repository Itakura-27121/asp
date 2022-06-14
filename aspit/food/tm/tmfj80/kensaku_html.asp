<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*              : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px">
        <col width="200px">
        <col width="100px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" colspan="2">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
                企業コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idKigyoCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strKigyoCodeFrom" class="txtAlphabet txtNum8" maxlength="8"
                 value="<% cwStr(apstrKigyoCodeFrom) %>" />
            </div>
            <div id="idKigyoCodeTextArea" class="left wrapTxtCodeFromArea nodisp">
                <textarea id="strKigyoCode" class="txtCode"><% cwStr(apstrKigyoCode) %></textarea>
                <input type="hidden" id="strKigyoCodeTemp" />
            </div>
            <div id="idKigyoCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strKigyoCodeTo" class="txtAlphabet txtNum8" maxlength="8"
                 value="<% cwStr(apstrKigyoCodeTo) %>" disabled />
            </div>
            <div id="idKigyoCodeShiteiMethod" class="left">
                <label for="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intKigyoCodeShiteiMethod"
                     id="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="intKigyoCodeShiteiMethod"
                     id="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="intKigyoCodeShiteiMethod"
                     id="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intKigyoCodeShiteiMethod"
                     id="intKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintKigyoCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
                企業名称
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strKigyoName" class="txtName" maxlength="50"
             value="<% cwStr(apstrKigyoName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header">
                外部FTPサーバ利用
        </td>
        <td class="cell_field" colspan="3">
            <div id="idFtpCodeShiteiMethod" class="left">
                <label for="intFtpCodeShiteiMethod_<% cwStr(G_CON_ALL_METHOD_VALUE) %>">
                    <input type="radio" name="intFtpCodeShiteiMethod"
                     id="intFtpCodeShiteiMethod_<% cwStr(G_CON_ALL_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_ALL_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintFtpCodeMethod, G_CON_ALL_METHOD_VALUE)) %>
                     />全て
                </label>
                <label for="intFtpCodeShiteiMethod_<% cwStr(G_CON_SETTEIZUMI_METHOD_VALUE) %>">
                    <input type="radio" name="intFtpCodeShiteiMethod"
                     id="intFtpCodeShiteiMethod_<% cwStr(G_CON_SETTEIZUMI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SETTEIZUMI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintFtpCodeMethod, G_CON_SETTEIZUMI_METHOD_VALUE)) %>
                     />設定済み
                </label>
                <label for="intFtpCodeShiteiMethod_<% cwStr(G_CON_MISETTEI_METHOD_VALUE) %>">
                    <input type="radio" name="intFtpCodeShiteiMethod"
                     id="intFtpCodeShiteiMethod_<% cwStr(G_CON_MISETTEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_MISETTEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintFtpCodeMethod, G_CON_MISETTEI_METHOD_VALUE)) %>
                     />未設定
                </label>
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">外部FTPサーバー送受信設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub
%>
