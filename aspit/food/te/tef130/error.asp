<!-- error.asp -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 12.6.7 新規作成 by 小川
'*  　　　　      : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>

<%
Sub asEditError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xErrMsg

	Select Case vErrCd
		Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
			xErrMsg = MSG_INF009

		Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		
		Case 3
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","勤怠基本マスタ")
		
		Case 4
		'「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
			xErrMsg = MSG_ERR030
		
		Case 5
		'「部署マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","部署マスタ")
        case 6
        '「店舗部署設定マスタに必要なデータが存在しませんでした」
		    xErrMsg = Replace(MSG_INF006,"{0}","店舗部署設定マスタ")
		case P_CON_UPDATE_SUCCESS
		'更新完了
			xErrMsg = MSG_INF003
		
		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007

		Case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	End Select

%>
<table align="center" height="100px" width="98%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xErrMsg %></span>
		</td>
	</tr>
</table>
<%
End Sub
%>