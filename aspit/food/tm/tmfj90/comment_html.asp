<!-- comment_html.asp -->
<%
Response.Charset = "Shift_JIS"



Sub asCreateHtml_Comment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Comment()
'*  機能概要    : 見出し設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmComment" name="frmComment">
<div id="divComment" class="divCommentFrame" style="height:auto; width:650px">

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmComment" />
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
<div id="divCommentMeisai" style="height:auto;">
</div>

<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

'業態検索レイヤ
Call csCreateGyotaiSearchLayerHtml_Param(True)


End Sub

%>

