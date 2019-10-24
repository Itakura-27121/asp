<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim xSimeEdit

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 締処理実行DIV
'--------------------------------------------------
%>
<div id="divShimeExe" class="nodisp" style="height:auto;"></div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
'締年月編集(YYYY年MM月度)
xSimeEdit = Left(apstrSimeNengetu, 4) & "年" & Right(apstrSimeNengetu, 2) & "月度"
%>
<div id="divMeisai" style="height:auto;">
	<table class="tbl_radius tbl_shadow tbl_border" style="width:700px;">
	<colgroup>
		<col width="20%">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			締年月
		</td>
		<td class="cell_field">
			<%=xSimeEdit%>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			締日
		</td>
		<td class="cell_field">
			<%=cfIIf(apintKessanDay = "99", "月末", apintKessanDay & "日")%>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			前回結果
		</td>
		<td class="cell_field">
			<div id="idSyoriMsg">
			<%=apstrSyoriMsg%>
			</div>
		</td>
	</tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" name="hidSimeYear" value="<%=Left(apstrSimeNengetu, 4)%>" />
	<input type="hidden" name="hidSimeMonth" value="<%=Mid(apstrSimeNengetu, 6)%>" />
</div>

<%
End Sub
%>
