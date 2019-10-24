<!-- title.asp -->
<%
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : ﾀｲﾄﾙ画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="73.7%;">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(P_CON_TITLE, apstrSubTitle, False) %></div>
			</td>
			<% If apstrMessage = "" Then %>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>" id="idSearchLayer" name="imgSearchLayer" 
				 alt="出力条件を非表示にします" class="img_button">
			</td>
			<% End If %>
		</tr>
		</table>
	</div>
</div>
