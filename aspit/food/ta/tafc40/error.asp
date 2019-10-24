<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
%>
<table height="70%" width="95%">
<tr>
	<td align="center">
		<span class = "color-red"><strong>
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
				Case "8888"
					'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
					Response.Write(MSG_ERR001)
                Case "9999"
					'「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。」
                    Response.Write(MSG_ERR057)
			
			'*** ﾒｯｾｰｼﾞ系 ***
				Case "10"
					'「登録が終了しました」
					Response.Write(MSG_INF001)
				Case "11"
					'「更新が終了しました」
					Response.Write(MSG_INF003)
			End Select
			%>
		<br></strong></span>
	</td>
</tr>
</table>
<script language="javascript">
<!--

<%
Select Case Cstr(apintErrCd)
	Case "0","3","4","6","7","10","11"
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
        <%Select Case apintShoriMode%>
        <%Case 1,2%>
            //検索 or 更新ボタン押下時エラー
		    $("#imgKensaku").toggle(true);
            $("#imgSearchLayer").toggle(true);
        <%Case Else%>
            //初期表示エラー
		    $("#imgKensaku").toggle(false);
            $("#imgSearchLayer").toggle(false);
        <%End Select%>
        $("#imgUpdate").toggle(false);
	<%If apblnKensakuData = True Then%>
	    //検索部非表示
	    asChangeKensakuDisplay("off");
	<%End If%>
<%
End Select
%>

//-->
</script>