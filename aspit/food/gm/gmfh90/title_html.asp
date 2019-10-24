<%
'************************************************************************
'*	ファイル名		: title_html.asp
'*	版数			: 001
'*	機能概要		: タイトル画面関連の表示処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Sub asMake_Html_Title()
'************************************************************************
'*	関数名			: Sub asMake_Html_Title
'*	版数			: 001
'*	機能概要		: タイトル画面のHTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
	<table border="0" cellspacing="0" cellpadding="0" height="45px">
	<tr>
		<td nowrap valign="top">
			<!--タイトル画像-->
			<img src="<% = P_CON_TITLE_IMAGE %>" width="<% = P_CON_TITLE_WIDTH %>" height="<% = P_CON_TITLE_HEIGHT %>">
		</td>
	</tr>
	</table>
	
	<!--ログイン情報-->
	<table border="1" cellspacing="1" cellpadding="2"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup>
		<col style="color:white; background-color:<% = MASTER_TABLE_TITLE %>" width="60px" />
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" width="200px" />
	</colgroup>
	<tr height="22px">
		<td nowrap>
			USER
		</td>
		<td nowrap>
			<% = apUserNm %>&nbsp;
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			<% = apKigyoHeader %>
		</td>
		<td nowrap>
			<% = apKigyoNm %>&nbsp;
		</td>
	</tr>
	</table>
<%
End Sub
%>
