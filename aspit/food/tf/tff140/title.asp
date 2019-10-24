<!-- title.asp -->
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%;">
		<tr>
			<td nowrap>
			<div class="divTitleBox3"><%= P_CON_TITLE %></div>
			</td>
			<td class="ShimeCancel_Mark nodisp" id="idShimeCancelMark">締解除</td>
			<td align="left">
				<img src="<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>" id="imgSearchLayer" name="imgSearchLayer"
				alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right">
			</td>
		</tr>
		</table>
	</div>
</div>
