<!-- title.asp Rev 11.7.18 -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************

	'個別JavaScript読み込み
	Call asCreateJavascript_title

%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%;">
		<tr>
			<td>
				<div class="divTitleBox3"><%= P_CON_TITLE %></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" class="img_button" 
				     alt="出力条件を非表示にします"
				     onclick="asjChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
	</div>
</div>
