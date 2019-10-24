<!--Revision 12.4.27 -->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="430px">
			<tr>
				<td>
					<div class="divTitleBox3"><%=P_CON_TITLE%></div>
				</td>
				<td class="cell_right">
					<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
					alt="出力条件を非表示にします"class="img_button" onclick="asjChangeKensakuDisplay();">
				</td>
			</tr>
		</table>
	</div>
</div>
