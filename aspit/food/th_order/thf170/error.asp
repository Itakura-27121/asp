<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td class="forMessage" style="text-align:center;">
		<%
		If apintDefault_ErrCd <> 0 Then
			Select Case apintDefault_ErrCd
			Case P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "発注基本"))
			Case P_CON_DEFAULT_ERRCD_TENPO_SELECT_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
			Case P_CON_DEFAULT_ERRCD_KAMOKU_SELECT__NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "科目"))
			Case P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "発注分類"))
			Case P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA
				Response.Write(MSG_INF028)
			Case P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "大分類"))
			Case P_CON_DEFAULT_ERRCD_HYOJIJUN_SELECT_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "発注入力表示順"))
			Case P_CON_DEFAULT_ERRCD_M_KIGYO_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "企業"))
			Case P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT
				Response.Write("発注基本マスタでソフトメリットを使用する設定となっています。本画面は利用出来ません。")
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
