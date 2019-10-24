<!-- error.asp -->

<%
'************************************************************************
'*  ファイル名   : error.asp
'*  機能概要     : ｴﾗｰ画面を表示
'*  備考         :
'*  更新履歴     : Rev 13.4.23 新規作成 by 江崎
'*               : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
%>

<%
Sub asEditError()
'************************************************************************
'*  関数名     : Sub asEditError() 
'*  機能概要   : ｴﾗｰ画面表示
'*  引数       : 無し
'*  戻り値     : 無し
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xErrMsg

	Select Case aplngErrorCd
		Case 1
		'「企業マスタが登録されていません」
			xErrMsg = Replace(MSG_INF005,"{0}","企業")

		Case 2
		'「店舗マスタが登録されていません」
			xErrMsg = Replace(MSG_INF005,"{0}","店舗")

		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007

		Case SQL_NG
		'エラー
			xErrMsg = cfIIf(cfSystemRetryPossible(aplngErrorCd), MSG_ERR001, MSG_ERR057)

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