<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
%>
<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case Cstr(apintErrCd)
			'*** ｴﾗｰ系 ***
				Case "1"
					'「企業マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "企業マスタ"))
				Case "2"
					'「店舗マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case "3"
					'「当画面では範囲外のデータが指定されています。<br>「戻る」ボタンで前画面へ戻って再度検索してください。」
					Response.Write(MSG_ERR020)
				Case "4"
					'「指定期間(日付)のデータは入力できません<br>期間を選択し直してください」
					Response.Write(MSG_ERR021)
				Case "5"
					'「売上基本マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "売上基本マスタ"))
				Case "6"
					'「指定された店舗のデータは入力できません<br>「戻る」ボタンで前画面へ戻って再度検索してください。」
					Response.Write(MSG_ERR020_1)
				Case "7"
					'「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
					Response.Write(MSG_ERR030)
				Case "99"
					'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
					Response.Write(MSG_ERR001)
			
			'*** ﾒｯｾｰｼﾞ系 ***
				Case "10"
					'「登録が終了しました」
					Response.Write(MSG_INF001)
				Case "11"
					'「更新が終了しました」
					Response.Write(MSG_INF003)
				Case "12"
					'「入力データが存在しないため、更新を行いませんでした」
					Response.Write(MSG_INF016)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>
<script language="javascript">
<!--

<%
Select Case Cstr(apintErrCd)
	Case "0","3","4","6","7","10","11","12"
%>	//検索画面表示
		//ﾎﾞﾀﾝ非表示
		$("#imgUpdate").toggle(false);
		//検索部非表示
		asChangeKensakuDisplay("off");

		<%If Cstr(apintErrCd) = "3" Or Cstr(apintErrCd) = "6" Or Cstr(apintErrCd) = "7" Then%>
		//ﾎﾞﾀﾝ非表示
		$("#imgKensaku").toggle(false);
		$("#imgSearchLayer").toggle(false);
		<%End If%>
<%
	Case Else
%>	//検索画面非表示
		//ﾎﾞﾀﾝ非表示
		$("#imgKensaku").toggle(false);
		$("#imgUpdate").toggle(false);
		$("#imgSearchLayer").toggle(false);
<%
End Select
%>


//-->
</script>