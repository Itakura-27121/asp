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
					Case P_CON_DEFAULT_ERRCD_MNT_HATCHUNYURYOKUHYOJIJUN_NODATA
						Response.Write(Replace(MSG_INF005, "{0}", "発注入力表示順"))
					Case P_CON_DEFAULT_ERRCD_KAMOKUSHITEI_ZENBUMON_FUKA
						Response.Write(MSG_INF027)
					Case P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA
						Response.Write(Replace(MSG_INF005, "{0}", "発注分類"))
					Case P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA
						Response.Write(MSG_INF028)
					Case P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA
						Response.Write(Replace(MSG_INF005, "{0}", "大分類"))
					Case P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT
						Response.Write("発注基本マスタでソフトメリットを使用する設定となっています。本画面は利用出来ません。")
                    Case P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS
                        'パラメータ不足エラーは特別にscriptで処理する（alert後画面遷移）
%>
<script>
<!--
window.onload = function () {
    asOnErrorParameterShortness(MSG_ERR020, MSG_ERR021);
};
-->
</script>
<%
                    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Response.Write(MSG_ERR001)
                    Case G_CON_RESULT_CODE_NG
                        Response.Write(MSG_ERR057)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
	</td>
</tr>
</table>
