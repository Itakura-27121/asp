<!-- error.asp -->
<%
'************************************************************************
'*	ファイル名　: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>

<%
Sub asMakeHtml_Error(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Error() 
'*  機能概要　: エラー画面表示
'*  引数　　　: vErrCd :情報CD
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Dim xErrorMessage

	xErrorMessage = afGetErrorMessage(vErrCd)
%>

<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="95%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><%= xErrorMessage %></span>
		</td>
	</tr>
</table>

<script Language="JavaScript">
<!--

//読込処理
$(function () {

<%Select Case Cstr(vErrCd)%>
<%	Case "1","2","3","4"%>
		//検索ﾎﾞﾀﾝ非表示
		$('#imgSearch').hide();
		//検索表示非表示ﾎﾞﾀﾝ非表示
		$('#idSearchLayer').hide();

<%	Case "10","11","12" %>
		
		//iPadOSにて、ピンチイン・ピンチアウトなどの操作で再レンダリングしないと検索ボタンが表示されない現象が初回検索時に発生。
		//暫定的な対応として、検索処理終了後、検索ボタン要素を右に移動する処理を追加し強制的に再レンダリングさせる。
		//(補足)margin-left: 0(px)だと要件を満たさなかった。
		<%	If cfEqDeviceType(G_CON_DEVICE_IPAD) Then%>
			$('#imgSearch').css("margin-left","1px");
		<%	End If%>
		
		//検索ﾎﾞﾀﾝはそのまま
		$('#imgSearch').show();
		//戻るﾎﾞﾀﾝはそのまま
		$('#imgBackToPreURL').show();
		//従業員名を表示
		$("#idSyainNm").text("<%=apstrSyainNm%>")

<%	Case Else%>
		if ($('#divKensaku').length==0){
			//検索ﾎﾞﾀﾝ非表示
			$('#imgSearch').hide();
			//検索表示非表示ﾎﾞﾀﾝ非表示
			$('#idSearchLayer').hide();
		}else{
			//検索ﾎﾞﾀﾝ表示
			$('#imgSearch').show();
		}
		//更新ﾎﾞﾀﾝ非表示
		$('#imgUpdate').hide();
		//送信ﾎﾞﾀﾝ非表示
		$('#imgMailSend').hide();
		//戻るﾎﾞﾀﾝはそのまま
		$('#imgBackToPreURL').show();
<%End Select%>

})

//-->
</script>

<%
End Sub
%>

<%
Function afGetErrorMessage(vErrCd)
'************************************************************************
'*  関数名　　: Function afGetErrorMessage(vErrCd) 
'*  機能概要　: エラーメッセージを取得
'*  引数　　　: vErrCd : エラーコード
'*  戻り値　　: メッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xErrorMessage

	xErrorMessage = ""

	Select Case Cstr(vErrCd)
		'●検索部エラー●
		Case "1"
		'「店舗マスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		Case "2"
		'「部署マスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","部署マスタ")
		Case "3"
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","勤怠基本マスタ")

		'●明細部メッセージ●
		Case "10"
		'「更新が終了しました。」
			xErrorMessage = MSG_INF003
		Case "11"
		'「従業員コード『○○○○』の従業員は存在しません」
			xErrorMessage = "従業員コード『" & aplngSyainCd & "』の従業員は存在しません。"
		Case "12"
		'「従業員『○○○○』さんは配置できません」
		'「配置できる従業員が存在しません<br>申請入力後、再度配置してください」
			If aplngSyainCd <> "" Then
				xErrorMessage = "従業員『" & apstrSyainNm & "』さんは配置できません。"
			Else
				xErrorMessage = "検索条件に当てはまり、配置できる従業員が存在しません。<br>申請入力後、再度配置してください。"
			End If
		Case "13"
			xErrorMessage = "警告条件に該当する従業員はいませんでした。"
		Case "14"
		'「検索データはありませんでした。」
			xErrorMessage = MSG_INF007
		Case "15"
		'「複写元が全て公休で設定されているため、複写処理を行うことができません。」
			xErrorMessage = "複写元が全て公休で設定されているため、複写処理を行うことができません。"
		Case "16"
			xErrorMessage = "警告条件に該当するデータは存在しませんでした。"

		'●メール送信メッセージ●
		Case "20"
		'「正常に送信されました。」
			xErrorMessage = MSG_INF019
		Case "21"
		'「送信に失敗しました。」
			xErrorMessage = MSG_ERR040

		'●共通エラー●
		Case "99"
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrorMessage = MSG_ERR001
	
	End Select


	afGetErrorMessage = xErrorMessage

End Function
%>