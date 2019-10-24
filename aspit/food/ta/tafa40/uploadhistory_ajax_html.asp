<!-- uploadhistory_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: uploadhistory_ajax_html.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************


Sub asCreateHtml_MeisaiUploadHistory()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUploadHistory()
'*  機能概要    : アップロード履歴画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
Dim xIdx
Dim xReloadFlg
Dim xJikkoDataFlg

	xReloadFlg = true
%>
<form name="frmULHistory">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">アップロード履歴</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table style="width:700px; margin-left:20px;">
		<tr><td align="right">※過去１００件分を表示</td></tr>
	</table>
			
	<div id="idULHistory_Header">
	<table class="tbl_radius tbl_shadow tbl_border cell_center" style="width:700px; margin-left:20px;">
		<colgroup>
			<col width="140px">
			<col width=" 80px">
			<col width=" 70px">
			<col width="110px">
			<col >
			<col width= "70px">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center">UL実行日時</td>
			<td class="common_search_cell_header cell_center">実行ﾕｰｻﾞID</td>
			<td class="common_search_cell_header cell_center">月度</td>
			<td class="common_search_cell_header cell_center">処理ｽﾃｰﾀｽ</td>
			<td class="common_search_cell_header cell_center">ULﾌｧｲﾙ</td>
			<td class="common_search_cell_header cell_center">ｴﾗｰ情報</td>
		</tr>
	</table>
	</div>
		
	<div id="idULHistory_List" style="width:100%;height:500px;overflow-y:auto;">
	<table class="tbl_radius tbl_shadow tbl_border cell_center" style="width:700px; margin-left:20px;">
		<colgroup>
			<col width="140px">
			<col width=" 80px">
			<col width=" 70px">
			<col width="110px">
			<col >
			<col width= "70px">
		</colgroup>

		<%
		For xIdx = 0 To ubound(xListTbl,2)
		%>	<tr>
				<td class="cell_field_even cell_center"><%=xListTbl(P_CON_JIKONITIJI,xIdx)%></td>	<%	'-- UL実行日時	%>
				<td class="cell_field_even cell_center"><%=xListTbl(P_CON_USERID,xIdx)%></td>		<%	'-- 実行ﾕｰｻﾞID	%>
				<td class="cell_field_even cell_center"><%=xListTbl(P_CON_NENGETU,xIdx)%></td>		<%	'-- 月度	%>
			<%	
			'-- 処理ｽﾃｰﾀｽによる表示の制御																'--	処理ｽﾃｰﾀｽ
			If cint(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then		'--	『処理中』
			%>	<td class="cell_field_even cell_center font_color_blue">処理中(<%=cint(xListTbl(P_CON_SYORISTATUS,xIdx))%>/5)</td>
			<%
			ElseIf cint(xListTbl(P_CON_SYORISTATUS,xIdx)) = 100	Then	'--	『正常終了』
			%>	<td class="cell_field_even cell_center">正常終了</td>
			<%
			ElseIf cint(xListTbl(P_CON_SYORISTATUS,xIdx)) = 101	Then	'--	『ｴﾗｰﾃﾞｰﾀあり』
			%>	<td class="cell_field_even cell_center font_color_red">エラーデータあり</td>
			<%
			ElseIf cint(xListTbl(P_CON_SYORISTATUS,xIdx)) = 102	Then	'--	『ﾃﾞｰﾀ不正』
			%>	<td class="cell_field_even cell_center font_color_red">ﾌｫｰﾏｯﾄｴﾗｰ</td>
			<%
			Else														'--	『異常終了』
			%>	<td class="cell_field_even cell_center font_color_red">異常終了</td>
			<%
			End If
			%>

				<td class="cell_field_even cell_center">
				<%																						'-- ULﾌｧｲﾙ
				if xListTbl(P_CON_BACKUP_FILE_PATH,xIdx) <> "" then
				%>	
					<a onclick="asUploadHistoryLayer_DownloadFile(<%= Trim(CStr(xListTbl(P_CON_SYORIID,xIdx)))%>, 1); return false;" href="javascript:void(0)">
						<%=xListTbl(P_CON_SEND_FILE_NAME,xIdx)%>
					</a>
				<%
				else
				%>	
					&nbsp;
				<%
				end if
				%>
				</td>

			<%	
			'-- 処理ｽﾃｰﾀｽによる表示の制御																'-- ｴﾗｰ情報
			Select Case cint(xListTbl(P_CON_SYORISTATUS,xIdx))
			Case 101, 102	'--	『ｴﾗｰﾃﾞｰﾀあり、ﾃﾞｰﾀ不正』
			%>	<td class="cell_field_even cell_center">
				<%
				if xListTbl(P_CON_ERR_FILE_PATH,xIdx) <> "" then
				%>			
					<img src="images/ix_leaf.gif" id="btnErrData" alt="エラー情報" class="img_button" onclick="asUploadHistoryLayer_DownloadFile(<%= Trim(CStr(xListTbl(P_CON_SYORIID,xIdx)))%>, 2)" WIDTH="14" HEIGHT="18">
				<%
				else
				%>	
					&nbsp;
				<%
				end if
				%>
				</td>
			<%	
			Case Else
				%>	<td class="cell_field_even cell_center">&nbsp;</td>
			<%
			End Select
			
			'-- 処理終了時はリロード解除
			If cint(xListTbl(P_CON_SYORISTATUS,xIdx)) >= 100 Then
				if clng(xListTbl(P_CON_SYORIID,xIdx)) = apIntSyoriId then
					xReloadFlg = false
				end if
			end if
			
			%>

			</tr>	
		<%next%>
	</table>
	</div>
	
	<input type="hidden" name="hidPhase" id="hidPhase" value="1">
	<input type="hidden" name="intSyoriId" 　id="intSyoriId" value="<%=apIntSyoriId%>">
	<input type="hidden" name="strSyoriTime" id="strSyoriTime" value="<%=apStrSyoriTime%>">
	<input type="hidden" name="hidReloadFlg" id="hidReloadFlg" value="1">
</form>

<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_FileDownload" action="uploadhistory_fileDL.asp" method="post">
	<input type="hidden" name="hidShoriID" id="idUploadHistoryLayer_FileDownload_ShoriID" value>
	<input type="hidden" name="hidFileKubun" id="idUploadHistoryLayer_FileDownload_FileKubun" value>
</form>

<%if xReloadFlg and apIntSyoriId <> 0 then%>
<script Language="JavaScript">
<!--
	asUploadHistorySetTimeout();

-->
</script>
<%end if%>

<%
End Sub


Sub asCreateHtml_MeisaiUploadHistory_Message(vErrorCd)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUploadHistory_Message()
'*  機能概要    : メッセージ画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Dim xMessage
	
	
	Select Case vErrorCd
		Case SQL_DATA_NONE
			xMessage = MSG_INF007
		Case Else
			xMessage = MSG_ERR001
	End Select

%>

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">アップロード履歴</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

	<table height="200px" align="center">
		<tr>
			<td align="center">
				<font color="red"><strong>
					<%
					Response.Write(xMessage)
					%>
				<br></strong></font>
			</td>
		</tr>
	</table>	

<%
End Sub
%>