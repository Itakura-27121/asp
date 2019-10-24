<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:550px; display:none">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cel_left" width="120px">
            表示件数
        </td>
        <td class="cell_field cel_left" >
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header cel_left" width="120px">
            廃棄区分
        </td>
        <td class="cell_field cel_left" >
            <div id="idHaikiKubun" class="left">
                <label for="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>">
                    <input type="radio" name="lngHaikiKubun"
                     id="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>"
                     value="<% cwStr(P_CON_HAIKIKUBUN_MENU) %>"
                     />メニュー
                </label>
                <label for="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>">
                    <input type="radio" name="lngHaikiKubun"
                     id="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>"
                     value="<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>"
                     />食材
                </label>
                <label for="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_ALL) %>">
                    <input type="radio" name="lngHaikiKubun"
                     id="lngHaikiKubun_<% cwStr(P_CON_HAIKIKUBUN_ALL) %>" checked
                     value="<% cwStr(P_CON_HAIKIKUBUN_ALL) %>"
                     />全て
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header cel_left" width="120px">
            廃棄理由コード
        </td>
        <td class="cell_field cel_left">
            <div id="idHaikiRiyuuCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strHaikiRiyuuCodeFrom" class="txtAlphabet txtNum8" maxlength="2"
                 value="<% cwStr(apstrHaikiRiyuuCodeFrom) %>" />
            </div>
            <div id="idHaikiRiyuuCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strHaikiRiyuuCodeTo" class="txtAlphabet txtNum8" maxlength="2"
                 value="<% cwStr(apstrHaikiRiyuuCodeTo) %>" disabled />
            </div>
            <div id="idHaikiRiyuuCodeMethod" class="left">
                <label for="lngHaikiRiyuuCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngHaikiRiyuuCodeMethod"
                     id="lngHaikiRiyuuCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                     />値指定
                </label>
                <label for="lngHaikiRiyuuCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngHaikiRiyuuCodeMethod"
                     id="lngHaikiRiyuuCodeMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header cel_left" width="120px">
            廃棄理由名称
        </td>
        <td class="cell_field cel_left" >
            ＊
            <input type="text" id="strHaikiRiyuuName" class="txtName" maxlength="30"
             value="<% cwStr(apstrHaikiRiyuuName) %>" />
            ＊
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
<%
'データ有りの場合のみ明細初期表示
If apblnMasterExistFlag = True Then
    Call asCreateHtml_MeisaiSearch
End If
%>

</div>


<%

'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
%>
<div id="divRegistLayer" class="PopupWrapper">
<%
Call asCreateHtml_KensakuRegistLayer()
%>

</div>


<%
End Sub



%>
