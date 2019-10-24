<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名      : error.asp
'*  機能概要        : メッセージ画面のHTML作成
'*  備考            :
'*  更新履歴　　　  : Rev 12.5.8 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
%>

<%
Sub asEditError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError(xErrCd) 
'*  機能概要　: エラー画面を表示
'*  引数　　　: xErrCd ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
	Dim xMsg

	Select Case xErrCd
	Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
		xMsg = MSG_INF009
	case 2
		'「企業マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","企業マスタ")
	case 3
		'「店舗マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
	case 4
		'「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
		xMsg = MSG_ERR030
	case 5
		' 「指定期間(日付)のデータは入力できません<br>期間を選択し直してください」
		xMsg = MSG_ERR021
	case 6
		'「売上基本マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
	case 9
		'更新完了
		xMsg = MSG_INF003
	case else
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select
%>
<!-- HTMLﾒｯｾｰｼﾞ表示 -->
<table align="center" height="100px" width="98%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
</table>
<% 
End Sub 
%>