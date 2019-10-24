<!-- Rev13.09.18 command_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<div class="divImageBox">
<table width="100%;">
<tr>
	<%'【左側コマンド部】%>
	<td width="35%;">
	<%
	If agintDefault_ErrCd = 0 Then
		Dim xIndex
		For xIndex = 0 to apCommand_BtnCnt -1
			If agintDataCategory <> CInt(Trim(CStr(apCommand_BtnTbl(P_DATACATEGORY, xIndex)))) Then
	%>
			<a href="#"><img border="0" class="img_left img_button" name="imgCmdShohinInfo<%=xIndex%>" 
			alt="<%=apCommand_BtnTbl(P_DATACATEGORY_NAME, xIndex)%>" 
			src="../sff010/images/<%=apCommand_BtnTbl(P_COMMAND_PIC, xIndex)%>" 
			onclick="asKensakuClick(<%=apCommand_BtnTbl(P_DATACATEGORY, xIndex)%>, 0);"></a>
	<%
			End If
		Next
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
	%>
		<a href="#"><img border="0" class="img_left img_button" name="imgCmdDownload" alt="ダウンロード" src="<%= G_CON_IMG_CMD_DOWNLOAD%>" onclick="afAjax_ReloadCatalogLayer();afAjax_ReloadDownloadLayer();"></a>
		<%End If%>
	</td>

	<%'【中央コマンド部】%>
	<td width="35%;">
		<%
		'カテゴリボタン表示制御
		Dim xblnBackBtn			'前のデータボタン表示用
		Dim xblnNextBtn			'次のデータボタン表示用
		Dim xBackIndex			'前のデータボタン用インデックス
		Dim xNextIndex			'次のデータボタン用インデックス
		If apCommand_CategoryCnt = 1 Then
			'カテゴリ項目数=1の場合
			xblnBackBtn = "hidden"
			xblnNextBtn = "hidden"
			xBackIndex  = 0
			xNextIndex  = 0
		ElseIf agintKomokuCategoryIndex = 0 Then
			'表示カテゴリ項目インデックスが先頭行の場合
			xblnBackBtn = "hidden"
			xblnNextBtn = "visible"
			xBackIndex  = 0
			xNextIndex  = agintKomokuCategoryIndex + 1
		ElseIf agintKomokuCategoryIndex = (apCommand_CategoryCnt -1) Then
			'表示カテゴリ項目インデックスが最終行の場合
			xblnBackBtn = "visible"
			xblnNextBtn = "hidden"
			xBackIndex  = agintKomokuCategoryIndex - 1
			xNextIndex  = agintKomokuCategoryIndex
		Else
			'上記以外
			xblnBackBtn = "visible"
			xblnNextBtn = "visible"			
			xBackIndex  = agintKomokuCategoryIndex - 1
			xNextIndex  = agintKomokuCategoryIndex + 1
		End If			
		%>
	
		<% If apCommand_CategoryCnt > 1 Then %>
			<table>
			  <tr>
			 <!-- 前のデータ -->
				<td>
				<img src="<%=P_CON_IMG_CMD_CATEGORY_PRE%>" class="img_button img_left" id="btnPrevData" 
				   alt="<%=Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY_NAME, xBackIndex)))%>"
			       onclick="asKensakuClick(<%=agintDataCategory%>, <%=CInt(Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY, xBackIndex))))%>);"
				   style="visibility:<%=xblnBackBtn%>">
				</td>
			  <!-- セレクトボックス -->
			    <td width="150px" align="center">
				<select id="idSelectCategory" class="divCommandSelect" onchange="asKensakuClick(<%=agintDataCategory%>, this.value);">
				<%
				Dim xSelected
				For xIndex = 0 to apCommand_CategoryCnt - 1 
					If agintKomokuCategory = CInt(Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY, xIndex)))) Then
						xSelected = "selected"
					Else
						xSelected = ""
					End If
				%>
					<option value="<%=apCommand_CategoryTbl(P_KOMOKU_CATEGORY, xIndex)%>" <%=xSelected%>>
					<%=apCommand_CategoryTbl(P_KOMOKU_CATEGORY_NAME, xIndex)%></option>
				<%
				Next
				%>
				</select>
			    </td>
		      <!-- 次のデータ -->
				<td>
		        <img src="<%=P_CON_IMG_CMD_CATEGORY_NEXT%>" class="img_button img_left" id="btnNextData"
			  	     alt="<%=Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY_NAME, xNextIndex)))%>"
   			         onclick="asKensakuClick(<%=agintDataCategory%>, <%=CInt(Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY, xNextIndex))))%>);"
				     style="visibility:<%=xblnNextBtn%>">
			    </td>
		      </tr>
		    </table>
		<% End If %>
	<%
	End If
	%>
	</td>

	<%'【右側コマンド部】%>
	<td align="right" nowrap>
	<%
	Call csCommonCommandButton("商品明細", Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_ANSHIN)
	%>
	</td>
</tr>
</table>
</div>
