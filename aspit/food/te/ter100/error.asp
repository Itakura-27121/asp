<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  機能概要　　　: メッセージ画面のHTML作成
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>

<%
Sub asEditError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError(xErrCd) 
'*  機能概要　: エラー画面を表示
'*  引数　　　: xErrCd ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
	Dim xMsg

	Select Case xErrCd
	Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
		xMsg = MSG_INF009
	case 2
		'「企業マスタに必要なデータが存在しませんでした。」
		xMsg = Replace(MSG_INF006,"{0}","企業マスタ")
	case 3
		'「店舗マスタに必要なデータが存在しませんでした。」
		xMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
	case 4
		'「部署マスタに必要なデータが存在しませんでした。」
		xMsg = Replace(MSG_INF006,"{0}","部署マスタ")
	case 5
		'「勤怠基本マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","勤怠基本マスタ")
	case 6
		'「従業員コード『***』の従業員は存在しません。」
		xMsg ="従業員コード『" & aplngReqEmployeeCD & "』の従業員は存在しません。 "
	case SQL_DATA_NONE
		'「検索データはありませんでした。」
		xMsg = MSG_INF007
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