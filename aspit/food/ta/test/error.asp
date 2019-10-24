<!-- error.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>

<%
Sub asEditError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
Dim xErrMsg

	Select Case vErrCd
		Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
			xErrMsg = "企業マスタより決算月・決算日を取得できませんでした"

		Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")

		Case 3
		'「メニュー部門マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","メニュー部門マスタ")

		Case 4
		'「処理対象企業、店舗の設定エラー」
			xErrMsg = "処理対象企業、店舗の設定エラー"

		Case 5
		'「ワーク企業情報更新できませんでした」
			xErrMsg = "ワーク企業情報更新できませんでした"

		Case 6
		'「レポート作成できませんでした」
			xErrMsg = "レポート作成できませんでした"

		Case 7
		'「処理対象の店舗がありません」
			xErrMsg = "処理対象の店舗がありません"
			
		Case 8
		'「チケット売上の更新に失敗しました」
			xErrMsg = "チケット売上の更新に失敗しました"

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
			<font color="red"><strong><%=xErrMsg%></strong></font>
		</td>
	</tr>
</table>
</div>
<%
End Sub
%>