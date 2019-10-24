<!-- title.asp -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成 by 池松
'*                : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><%= P_CON_TITLE %></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" class="img_button" 
				     alt="検索条件を閉じる">
			</td>
		</tr>
		</table>
	</div>
</div>
