<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<span class="forMessage">
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "企業仕入先"))
					Case 4
						Response.Write(Replace(MSG_INF005, "{0}", "科目"))
					Case 5
						Response.Write("対象伝票がありません。再度検索してください。")
					Case 6
						Response.Write("在庫基本マスタの締年月が設定されていません。<BR>管理者に連絡してください。")
					Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
						Response.Write(MSG_ERR001)
					Case Else
						Response.Write(MSG_ERR057)
				End Select
			End If
			%>
        </span>
	</td>
</tr>
</table>
