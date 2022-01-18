<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SEARCH
		apstrTitle_Title = "オーダーブック作成支援"
	Case P_CON_SHORI_MODE_MENU_MEISAI
		apstrTitle_Title = "オーダーブック作成支援"
	Case P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI
		apstrTitle_Title = "オーダーブック作成支援"
	Case P_CON_SHORI_MODE_OB_PATTERN
		apstrTitle_Title = "オーダーブック作成支援(パターン登録)"
End Select
If apblnConst_DebugMode And InStrRev(Session("DB_CONNECTSTRING_MSSQL"), "aspitdbdev2008") > 0 Then
	apstrTitle_Title = apstrTitle_Title & "<span class=""forMessage"" style=""font-size:12px;"">デバッグモード</span>"
End If

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ErrCd = 0) And (apintHacchuBunruiMeisai_ExecuteSupport <> P_CON_EXECUTE_SUPPORT_WAIT)
%>



<div class="divTitleBox1 divTitleBox1_ta">
	<div class="divTitleBox2 divTitleBox2_ta">
		<%If apblnTitle_ButtonFlag Then%>
		<table width="90%" style="min-width: 620px">
		<tr>
			<td nowrap>
				<div class="divTitleBox3"><%= apstrTitle_Title%></div>
			</td>
			<td style="padding-left: 3px;">
				<span id="idGuidanceLink" class="forLinkText"></span>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<%Else%>
		<div class="divTitleBox3"><%= apstrTitle_Title%></div>
		<%End If%>
	</div>
</div>
