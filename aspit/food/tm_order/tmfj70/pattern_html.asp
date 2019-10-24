<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : パターン名称設定のHTMLを出力
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' テーブル部
'--------------------------------------------------
%>
<br>
<form id="frmPatternName" name="frmPatternName">
<div style="height:auto; width:650px; margin-left:30px">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmPatternName" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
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
<div id="divMeisai" style="height:auto; width:600px;">
</div>

<%
'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuInsertLayer()
%>

<%
End Sub
%>


<%
Sub asCreateHtml_KensakuInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuInsertLayer()
'*  機能概要    : 新規登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper" style="margin-top:150px; margin-left:10px;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">発注点数量パターン新規登録</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:400px; padding: 70px 60px 70px 60px;">
        <div id="spanMessage_Insert" class="forMessage" align="center"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
    <form id="frmInsert" name="frmInsert">
        <table width="400px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header">
                発注点数量パターン名称
            </td>
        </tr>
        <tr>
            <td class="cell_field" nowrap>
                <input type="text" id="strPatternName_Insert" class="txtName" maxlength="30" style="width:350px"
                 value="" />
                 <img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" style="margin-top:2px" />
            </td>
        </tr>
        </table>
        <span style="color:red; padding-top:5px; position:absolute;">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
        <div style="width: 100%">
            <img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" name="imgInsert_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
    </form>
    </div>
</div>

<%
End Sub
%>
