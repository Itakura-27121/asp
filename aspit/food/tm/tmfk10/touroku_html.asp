<!-- touroku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Touroku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Touroku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx

    '基点日の設定
    apstrKitenDay = Mid(cfSetDateTime(), 1, 10)
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmTouroku" name="frmTouroku">
<div id="divTouroku" class="" style="height:auto; width:650px" hidden>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmTouroku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <%'登録画面遷移用hidden項目 %>
    <input type="hidden" id="idPrevNextMode"     value="0"   /> <%'「初期：0」「前へ："1"」「次へ："2"」 %>
    <input type="hidden" id="idSourceGamenNo"    value="0"   /> <%'元画面の画面番号 %>
    <input type="hidden" id="idCommitMode"       value="<% cwStr(P_CON_COMMIT_MODE_NORMAL) %>"   /> <%'最終確定モード（0：通常を初期値で保持） %>
    <input type="hidden" id="idKigyoCd"    value="0"   /> <%'編集対象の企業CD（初期値0） %>
    <input type="hidden" id="idTenpoCd"    value="0"   /> <%'編集対象の店舗CD（初期値0） %>
    <input type="hidden" id="idPosType"    value="0"   /> <%'編集対象のPOS種別（初期値0） %>
    <input type="hidden" id="idKeiroCd"    value="0"   /> <%'編集対象の経路CD（初期値0） %>
    <input type="hidden" id="idNextGamenNo" value="0"  /> <%'次画面の番号 %>

    <input type="hidden" id="idhidProcID" value="" />       <% 'プロセスIDの一時退避（POS登録の共通JS部分で使用する） %>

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
'店舗検索レイヤー用
Call csCreateTenpo_tmfk10_SearchLayerHtml_Param(false)

'固有ポップアップレイヤ
Call csCreateKigyoSearchLayerHtml_Param(false)

'--------------------------------------------------
' POS機種登録レイヤ
'--------------------------------------------------
Call asCreateHtml_RegistrationPos()

End Sub




%>

