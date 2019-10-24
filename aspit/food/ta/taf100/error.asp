<!-- Rex 11.6.2 error.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case cstr(apintErrCd)
				case 1	'--- 実績入力不可の場合
					Response.Write(MSG_ERR020)	
				case 2	'--- 実績入力不可（画面遷移時の店舗が閉店店舗）の場合
					Response.Write(MSG_ERR020_1)	
				Case 10	'--- 検索データなし
					Response.Write(MSG_INF007)
				Case 13	'--- 実績入力不可（閉店店舗ﾛｸﾞｲﾝ時）の場合
					Response.Write(MSG_ERR030)
				Case 21
					Response.Write(Replace(MSG_INF006, "{0}", "企業マスタ"))
				Case 22
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				Case Else
					Response.Write(MSG_ERR001)
			End Select			
			%>
		<br></strong></font>
	</td>
</tr>
</table>