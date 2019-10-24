<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>

<%
Sub asMakeErrorHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
	If Request("processing") <> "" and Request("processing") <> P_CON_PHASE_DOWNLOAD Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSrchWriteTime)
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
					'「小口現金基本マスタが登録されていません。」
					Response.Write(Replace(MSG_INF005, "{0}", "小口現金基本"))
				Case "2"
					'「店舗マスタに必要なデータが存在しませんでした」
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case "99"
					'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
					Response.Write(MSG_ERR001)
			
			'*** ﾒｯｾｰｼﾞ系 ***
				Case "3"
					'「検索データはありませんでした」
					Response.Write(MSG_INF007)
				Case "4"
					'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
					Response.Write(MSG_ERR018)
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
Select Case Cstr(apintPhase)
	Case P_CON_PHASE_PREVIEW,P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
%>
		$("#divMeisaiForPDF").show();
<%
	Case P_CON_PHASE_DOWNLOAD
%>
		$("#divMeisaiDownload").show();
<%
End Select

Select Case Cstr(apintErrCd)
	Case "3","4","99"
	Case Else
%>		//各ﾎﾞﾀﾝﾎﾞﾀﾝ非表示

		$("#imgSearch").hide();
		$("#imgPreview").hide();
		<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			$("#imgDownload").hide();
		<% End If%>
		$("#imgPdfBase").hide();
		$("#imgSearchLayer").hide();
		
		//検索部非表示
		if ($("#divKensaku").length!=0){
			$("#divKensaku").hide();
		}
		if ($("#imgSearchLayer").length!=0){
			$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF %>");
			$("#imgSearchLayer").attr("alt","出力条件を表示します");
		}
<%
End Select
%>

//-->
</script>

<%
End Sub
%>