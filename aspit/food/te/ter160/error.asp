<!-- error.asp -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev12.7.9 新規作成 by 佐藤
'*                : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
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
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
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
		'「部署マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","部署マスタ")

		Case 4
		'「検索データなし」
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