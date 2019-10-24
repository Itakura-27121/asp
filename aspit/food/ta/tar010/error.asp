<!-- error.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rer 11.6.16 新規作成 by T.Yamamura
'*                : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
%>

<%
Sub asEditError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  版数　　　: 11.6.16
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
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
''		'「ワーク企業情報更新できませんでした」
''			xErrMsg = "ワーク企業情報更新できませんでした"
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001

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
		'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください」
			xErrMsg = MSG_ERR001
           
		Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください」
			xErrMsg = MSG_ERR001

		Case G_CON_RESULT_CODE_NG
		'「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください」
			xErrMsg = MSG_ERR001

	End Select

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
	<div id="divError" style="width:100%; min-height:50px; height: auto !important; height:50px;">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="50px" width="100%">
		<tr valign="center">
			<td nowrap align="center">
				<span class = "forMessage"><strong><%=xErrMsg%></strong></span>
			</td>
		</tr>
	</table>
	</div>
<form name="frmMeisai">
	<input type="hidden" name="selMeisaiTenpo">
</form>
<%
End Sub
%>