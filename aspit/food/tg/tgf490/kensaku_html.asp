<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
%>
<form id="frmShime" name="frmShime" action="default.asp" method="post" onsubmit="return false">
<div id="divShimeInfo" style="height:auto; width:620px; padding:10px 10px 10px 20px;">
	<% 
	Call asCreateHtml_ShimeInfo()
	 %>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="strWorkCreateDate" />
<input type="hidden" id="intShoriMode"          value="<% cwStr(apintShoriMode) %>" />
<input type="hidden" id="strSourceId" />
</div>
<div id="divSaishinInfoGetFailedMsg" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
<table width="620px">
<tr>
	<td>
    <div class="forMessage" id="spanSaishinInfoGetFailedMsg" style="width:100%; text-align:center;"></div>
    </td>
    <td>
    <img class="img_button" name="imgReDisplay" alt="再表示" title="再表示" onclick="frmShime.submit();"
     src="<% cwStr(G_CON_IMG_BTN_REDISPLAY) %>">
    </td>
</tr>
</table>
</div>
</form>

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