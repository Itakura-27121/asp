<!-- error.asp -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.16 新規作成 by 佐藤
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
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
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
		'「メニュー部門マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","メニュー部門マスタ")
			
		Case 6
			'「地区マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","地区マスタ")	
		
		Case 7
			'「業態マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","業態マスタ")	

		Case 8
			'「メニューグループマスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","メニューグループマスタ")	


		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007

		Case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	End Select

%>
<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xErrMsg %></span>
		</td>
	</tr>
</table>
</div>
<%
End Sub
%>