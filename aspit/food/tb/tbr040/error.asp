<!-- error.asp Rev 12.3.15 -->

<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本 
'************************************************************************
%>

<%
Sub asEditError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本 
'************************************************************************
Dim xErrMsg

	Select Case Cstr(vErrCd)
		Case "0"
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007

		Case "1"
		'「店舗マスタ関連に必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ関連")

		Case "2"
		'「勤怠マスタ関連に必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","勤怠マスタ関連")

		Case "3"
		'「企業マスタ関連に必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","企業マスタ関連")

		Case "4"
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","勤怠基本マスタ")

		Case "10"
		'「処理対象の企業がありません」
			xErrMsg = "処理対象の企業がありません"
		
		Case "20"
		'「更新が終了しました。」
			xErrMsg = MSG_INF003
			
		Case "30"
		'「削除が終了しました。」
			xErrMsg = MSG_INF002

		Case "99"
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	
	End Select

%>
<div id="divError" style="width:100%; height:200px;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr valign="center">
		 <td class="forMessage" style="text-align:center;">
			<%=xErrMsg%>
		</td>
	</tr>
</table>
</div>
<script language="javascript">
<!--
	<% If vErrCd <> "" Then %>
	$("#idHidErrorFlg").val("1");
	<% End If %>
//-->
</script>
<%
End Sub
%>