<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
%>
<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case apintErrCd
			'*** エラー系 ***
				Case P_CON_ERR_MNT_NODATA
					'「企業マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "光熱費管理マスタ"))
				Case P_CON_ERR_TENPO_NODATA
					'「店舗マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case 7
					'「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
					Response.Write(MSG_ERR030)
				Case P_CON_ERR_DATABASE_ERROR
					'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
					Response.Write(MSG_ERR001)
			
			'*** メッセージ系 ***
				Case 10
					'「登録が終了しました」
					Response.Write(MSG_INF001)
				Case 11
					'「更新が終了しました」
					Response.Write(MSG_INF003)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>
<script type="text/javascript">
<!--

<%
Select Case Cstr(apintErrCd)
	Case "10","11"
%>	//検索画面表示
		//ボタン非表示
		$("#imgUpdate").toggle(false);
		//検索部非表示
		asChangeKensakuDisplay("off");

<%
	Case Else
%>	//検索画面非表示
		//ボタン非表示
		$("#imgKensaku").toggle(false);
		$("#imgUpdate").toggle(false);
		$("#imgSearchLayer").toggle(false);
	<%If apblnKensakuData = True Then%>
		//検索部非表示
		asChangeKensakuDisplay("off");
	<%End If%>
<%
End Select
%>

//-->
</script>