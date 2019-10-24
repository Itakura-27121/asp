<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>

<%
Sub asMakeErrorHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************

	If Request("processing") <> "" Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrCreateDate)
		End If%>

<%	End If%>

<center>
<table width="95%" height="200px">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case Cstr(apintErrCd)
			'*** ｴﾗｰ系 ***
				Case "1"
					'「企業マスタより決算月・決算日を取得できませんでした」
					Response.Write(MSG_INF009)
				Case "2"
					'「店舗マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case "3"
					'「企業マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "企業マスタ"))
				Case "4"
					'「当画面では範囲外のデータが指定されています。<br>「戻る」ボタンで前画面へ戻って再度検索してください。」
					Response.Write(MSG_ERR020)


				Case "99"
					'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
					Response.Write(MSG_ERR001)
			
			'*** ﾒｯｾｰｼﾞ系 ***
				Case "10"
					'「検索データはありませんでした」
					Response.Write(MSG_INF007)
'				Case "11"
'					'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
'					Response.Write(MSG_ERR018)
				Case "12"
					'「売上基本マスタが登録されていません」
					Response.Write(Replace(MSG_INF005, "{0}", "売上基本"))
'				Case "13"
'					'「時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。」
'					Response.Write(MSG_ERR029)
'				Case "14"
'					'「対象期間、または出力時間区分(精算時間/オーダー時間)、または時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。」
'					Response.Write(P_CON_MSG_ERR001)
'				Case "15"
'					'「出力時間区分(精算時間/オーダー時間)の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。」
'					Response.Write(P_CON_MSG_ERR002)
				Case "11", "13", "14", "15"
					'「対象期間、または出力時間区分(精算時間/オーダー時間)、または時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。」
					Response.Write(P_CON_MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>
</center>

<script language="javascript">
<!--

<%
Select Case Cstr(apintErrCd)
	Case "10","11","13","14","15", "99"
%>	//何もしない

<%
	Case Else
%>		//各ﾎﾞﾀﾝ非表示

		$("#imgSearch").hide();
		$("#imgPreview").hide();
		$("#imgPdfBase").hide();
		$("#imgSearchLayer").hide();
		
		//検索部非表示
		if ($("#divKensaku").length!=0){
			$("#divKensaku").hide();
		}
<%
End Select
%>

//-->
</script>

<%
End Sub
%>