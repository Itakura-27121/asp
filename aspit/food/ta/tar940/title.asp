<!-- title.asp -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.3 新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><%cwStr(P_CON_TITLE)%></div>
			</td>
			<td align="right">
				<img src="<%cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA)%>" id="idSearchLayer" name="imgSearchLayer" class="img_button" 
				     alt="出力条件を非表示にします">
			</td>
		</tr>
		</table>
	</div>
</div>
