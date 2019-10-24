<!-- error.asp Rev 11.7.18 -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
%>

<%
Sub asEditError(xintErrCd, xintLogInput)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: xintErrCd    :情報CD
'*  引数　　　: xintLogInput :ログ出力(0:出力しない 1:出力する)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
Dim xstrErrMsg

	Select Case xintErrCd
		Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
			xstrErrMsg = MSG_INF009

		Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
			xstrErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")

		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xstrErrMsg = MSG_INF007

		Case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xstrErrMsg = MSG_ERR001
	End Select

	if xintLogInput = 1 then
		if PG_KANSHI = "ON" then
			' 操作監視履歴意終了を出力
			call cfSrchWriteEndLog(false, apstrDateTime)
		end If
	end if


	'個別JavaScript読み込み
	Call asCreateJavascript_error

%>
<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xstrErrMsg %></span>
		</td>
	</tr>
</table>
</div>
<form name="frmKensaku" id="idFrmKensaku"  method="POST" action="../tar01<%=apintScreenId%>/default.asp" target="_self" onsubmit="return false">
	<input type="hidden" name="hidNextSearchExecuteFlg" value="0">
</form>
<script Language="JavaScript">
<!--

	asjErrorDisplay(<%=xintErrCd%>);


-->
</script>

<%
End Sub
%>