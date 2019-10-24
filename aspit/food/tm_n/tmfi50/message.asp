<!-- message.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: message.asp
'*  機能概要	: メッセージ画面を表示
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成 by 井上
'************************************************************************

Sub asEditMessage(vMsgCd)
'************************************************************************
'*  関数名　　: Sub asEditMessage(vMsgCd) 
'*  機能概要　: メッセージ画面を表示
'*  引数　　　: vMsgCd ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
	Dim xMsg

	Select Case vMsgCd
		Case 1
			'「登録が完了しました」
			xMsg = "登録が完了しました"
		case 2
			'「店舗マスタに必要なデータが存在しませんでした」
			xMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		case else
			'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	end select
%>
<!-- HTMLﾒｯｾｰｼﾞ表示 -->
<table align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
</table>
<% 
End Sub 
%>