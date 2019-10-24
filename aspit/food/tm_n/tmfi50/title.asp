<!-- title.asp -->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
%>
<div class="divTitleBox1 divTitleBox1_th">
	<div class="divTitleBox2 divTitleBox2_th">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><%= P_CON_TITLE %></div>
			</td>
			<td>
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>" id="idSearchLayer" name="imgSearchLayer"
				 class="img_button img_right" alt="出力条件を非表示にします">
			</td>
		</tr>
		</table>
	</div>
</div>
