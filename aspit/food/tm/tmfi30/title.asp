<!-- title.asp -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<div class="divTitleBox1 divTitleBox1Red">
	<div class="divTitleBox2 divTitleBox1Red">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><%=P_CON_TITLE%></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;">
			</td>
		</tr>
		</table>
	</div>
</div>

