<!-- title.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3">売上日報(遷移テスト用A)</div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;"
				 onclick="asChangeKensakuDisplay();" WIDTH="120" HEIGHT="30">
			</td>
		</tr>
		</table>
	</div>
</div>
