<!-- title.asp -->
<%
'************************************************************************
'*	ファイル名　: title.asp
'*  機能概要　　: タイトル画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Title()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Title()
'*  機能概要　: タイトル部メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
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
				<img src="<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>" id="idSearchLayer" name="imgSearchLayer"
				 class="img_button" alt="検索条件を閉じる" onclick="asChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>