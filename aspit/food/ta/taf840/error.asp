<!-- Rev 11.7.13 error.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case cstr(apintErrCd)
				Case 3
				Case 10	'--- 検索データなし
					Response.Write(MSG_INF007)
				case 11	'--- 画面遷移時の表示条件エラーの場合
					Response.Write(MSG_ERR020)	
				case 12	'--- 実績入力不可の場合
					Response.Write(MSG_ERR021)
				case 13	'--- 実績入力不可（閉店店舗）の場合
					Response.Write(MSG_ERR020_1)	

				Case "20"	'--- 登録が終了しました
					Response.Write(MSG_INF001)
				Case "21"	'--- 更新が終了しました
					Response.Write(MSG_INF003)
				
				Case 31
					Response.Write(Replace(MSG_INF006, "{0}", "企業マスタ"))
				Case 32
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case 34	'--- 実績入力不可（閉店店舗ﾛｸﾞｲﾝ時）の場合
					Response.Write(MSG_ERR030)

				Case Else
					Response.Write(MSG_ERR001)
			End Select
			
			'■ﾎﾞﾀﾝ制御
			''apBlnImgSearchVisible = "false"	'--- 検索ﾎﾞﾀﾝ
			%>
		<br></strong></font>
	</td>
</tr>
</table>