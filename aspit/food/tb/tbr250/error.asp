<!-- error.asp -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev12.9.10 新規作成 by 佐藤
'*            	  : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田 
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
'*  更新履歴　: Rev12.9.10 新規作成 by 佐藤
'*            : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田 
'************************************************************************
Dim xErrMsg

	Select Case vErrCd
		Case P_CON_ERR_KIGYO
		'「企業マスタより決算月・決算日を取得できませんでした」
			xErrMsg = MSG_INF009

		Case P_CON_ERR_TENPO
		'「店舗マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		
		Case P_CON_ERR_BUSHO
		'「部署マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","部署マスタ")

		Case P_CON_ERR_WARNING
		'「環境設定より警告設定の登録を行ってください。」
			xErrMsg = "環境設定より警告設定の登録を行ってください。"

		Case P_CON_ERR_SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007

		Case P_CON_ERR_SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	End Select

%>
<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span  class="forMessage"><% = xErrMsg %></span>
		</td>
	</tr>
</table>
</div>
<%
End Sub
%>