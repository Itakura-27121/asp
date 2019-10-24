<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.2 新規作成  by 池松
'************************************************************************
%>

<%
Sub asEditError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :ｴﾗｰCD
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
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
		Case 4
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
			xErrMsg = MSG_ERR018
		Case 5
			'「ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
			xErrMsg = MSG_ERR019
		Case 6
			'「地区マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","地区マスタ")	
		Case 7
			'「業態マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","業態マスタ")
		Case 8 
			' 「当画面では範囲外のデータが指定されています。<br>「戻る」ボタンで前画面へ戻って再度検索してください。」
			xErrMsg = MSG_ERR020
		case SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007
		case SQL_DATA_DEL
			'「ユーザによりデータが削除されています<br>検索をやり直してください」
			xErrMsg = MSG_ERR002
		case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	End Select
%>

<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPgId%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
	<div id="divError" style="width:100%; height: auto !important;">
	  <table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="50px">
		<tr valign="center">
			<td nowrap align="center">
				<span style="color: red; font-weight: bold;"><% = xErrMsg %></span>
			</td>
		</tr>
	  </table>
	</div>

<%  If vErrCd = 8 Then
		'画面遷移用hidden項目(ｴﾗｰｺｰﾄﾞ8…戻り遷移がある場合のみ設定)
		Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml() 
	End If
%>
</form>
<%
End Sub
%>