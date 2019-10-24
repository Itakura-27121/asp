<!-- Rev13.10.31 meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai() 
'*  機能概要	: 明細画面のHTMLを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'************************************************************************
	
	
	'-------------------------------------------------------
	' メッセージ表示部のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_Message()
	
	
	'-------------------------------------------------------
	' ページヘッダ出力
	'-------------------------------------------------------
	Call asCreateHtml_Meisai_PageHeader()
		
	
	'-------------------------------------------------------
	'Ajax処理関連のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_AjaxWait()
	
	
	'-------------------------------------------------------
	' 明細区分別のHTMLを出力
	'-------------------------------------------------------
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_MITUMORI
			Call asCreateHtml_Meisai_Mitumori()
		Case P_CON_MEISAI_KUBUN_SHOHIN
			Call asCreateHtml_Meisai_Shohin()
	End Select
	
	
	'-------------------------------------------------------
	' 各種レイヤーHTMLを出力
	'-------------------------------------------------------
	Call asCreateHtml_DownloadLayer()		'ダウンロードレイヤー
	Call asCreateHtml_PublishLayer()		'見積書発行レイヤー
	Call asCreateHtml_OutputAddressLayer()	'連絡票出力レイヤー
	'エクセルダウンロードDIV
	Call asCreateHtml_Common_ExcelDownload()
	
End Sub
%>


<%
Sub asCreateHtml_Meisai_PageHeader()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_PageHeader() 
'*  機能概要	: 明細画面のHTMLを出力する(ページヘッダ)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
	Dim xIdx
	Dim xTitle

	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xTitle = "件数：" & apMeisai_MeisaiCount & "件(" & apMeisai_PageCnt & "ぺージ)"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xTitle = "商品数：" & apMeisai_MeisaiCount & "(" & apMeisai_PageCnt & "ぺージ)"
	End Select
%>
<table style="width:900px;">
<colgroup>
	<col width="190px">
	<col width="170px">
	<col width="60px">
	<col width="60px">
	<col width="60px">
	<col width="170px">
	<col width="190px">
</colgroup>
<tr>
	<td class="cell_left">
		<img src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button">
	</td>
	<td class="cell_right">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> 1) Then%>
		<img src="<%= P_CON_IMG_BUTTON_PAGE_FIRST%>" alt="最初のページ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_center">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> 1) Then%>
		<img src="<%= P_CON_IMG_BUTTON_PAGE_PREV%>" alt="前のデータ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_center">
		<%If apMeisai_PageCnt <> 1 Then%>
		<select id="idSelectMeisaiPage" onchange="afMovePage(this.value);">
			<%For xIdx = 1 To apMeisai_PageCnt%>
			<option value="<%= xIdx%>" <%= cfCompareToSelected(apMeisai_CurrentPage, xIdx)%>><%= xIdx%></option>
			<%Next%>
		</select>
		<%End If%>
	</td>
	<td class="cell_center">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> apMeisai_PageCnt) Then%>
		<img src="<%= P_CON_IMG_BUTTON_PAGE_NEXT%>" alt="次のデータ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_left">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> apMeisai_PageCnt) Then%>
		<img src="<%= P_CON_IMG_BUTTON_PAGE_LAST%>" alt="最後のページ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_right">
		<%=xTitle%>
	</td>
</tr>
</table>
<%
End Sub
%>


<%
Sub asCreateHtml_Meisai_Mitumori()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Mitumori() 
'*  機能概要	: 明細画面のHTMLを出力する(見積一覧)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
	Dim xIdx
	Dim xBackHeaderTitle
	Dim xBackHeaderKey
	Dim xMeisaiColGroupHtml

	xMeisaiColGroupHtml = ""
	xMeisaiColGroupHtml = xMeisaiColGroupHtml & "<colgroup>"
	xMeisaiColGroupHtml = xMeisaiColGroupHtml & "	<col width='45px'>"
	xMeisaiColGroupHtml = xMeisaiColGroupHtml & "	<col width='5px'>"
	xMeisaiColGroupHtml = xMeisaiColGroupHtml & "	<col width='*'>"
	xMeisaiColGroupHtml = xMeisaiColGroupHtml & "</colgroup>"
%>

<%'商品情報部%>
<div class="LargeSegmentBlock FullWidth">
	<%'ヘッダ + 表示切替ボタン%>
	<div class="LargeSegmentTitleHeader">
		<table width="100%">
		<tr>
			<td class="cell_left">
				見積一覧
			</td>
			<td class="cell_right">
				<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="見積一覧の表示を切り替えます">
			</td>
		</tr>
		</table>
	</div>
	<%'表示切替領域%>
	<div id="idLargeSegmentToggleBlock_Mitumori" class="LargeSegmentToggleBlock">
		<%'見出し%>
		<div class="LargeSegmentMidashi">
			<%Call asCreateHtml_Meisai_Midashi("見積")%>
		</div>
		<%'見積情報明細%>
		<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
		
			<%If CStr(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_TITLE, xIdx)) <> "" _
			     And _
			     ( CStr(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_CODE, xIdx)) <> xBackHeaderKey _
			       Or _
			       CStr(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_TITLE, xIdx)) <> xBackHeaderTitle ) Then%>
		<div class="MitumoriMeisaiHeader">
			<table width="100%" height="100%">
			<tr>
				<td class="cell_left">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_TITLE, xIdx)%>：
				<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_CODE, xIdx)%>&nbsp;
				<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_NAME, xIdx)%>
				</td>
			</tr>
			</table>
		</div>
			<%End If%>
		
		<div class="MitumoriMeisaiBlock_<%If xIdx Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
			<table width="100%">
			<colgroup>
				<col width="7%">
				<col width="*">
				<col width="18%">
				<col width="45%">
				<col width="18%">
			</colgroup>
			<tr>
				<td height="100%" rowspan="3">
					<table height="100%">
					<tr height="*">
						<td nowrap>
							<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SELECTED_FLAG, xIdx), "1")%>
							 onclick="afAjax_ReloadSelectedListBlock('<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_ORDER, xIdx)%>', this.checked);">
							<label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_ORDER, xIdx)%>．</label>
						</td>
					</tr>
					</table>
				</td>
				<td height="100%" rowspan="3">
					<table height="100%">
					<tr>
						<td nowrap>
							見積書番号：
							<span name="linkMeisaiMitumoriNum" id="linkMeisaiMitumoriNum_<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_ORDER, xIdx)%>"
							 class="MitumoriNumber forLinkText" onclick="afPopupMitumoriInfo('<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_MITUMORI_NUM, xIdx) %>');">
								<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_MITUMORI_NUM, xIdx)%></span>
						</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
						<td class="cell_right">担当者</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_TANTOU, xIdx)%></td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
					<%If apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SHOHIN_COUNT, xIdx) > 0 Then%>
						<td class="cell_right">商品</td>
						<td class="cell_left">：</td>
						<td class="cell_left">
							<%= afFormatTextLength(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SHOHIN_NAME, xIdx), 34, 2)%>
							<%If apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SHOHIN_COUNT, xIdx) > 1 Then%>
							&nbsp;他<%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SHOHIN_COUNT, xIdx) - 1%>件
							<%End If%>
						</td>
					<%Else%>
						<td colspan="3">&nbsp;</td>
					<%End If%>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
					<%If apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SHOHIN_COUNT, xIdx) > 0 Then%>
						<td class="cell_right">採用数</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_SAIYO_COUNT, xIdx)%>件</td>
					<%Else%>
						<td colspan="3">&nbsp;</td>
					<%End If%>
					</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td colspan="2">
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
						<td class="cell_right"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_MITUMORI_SAKI, xIdx)%></td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_TOKUISAKI_NAME, xIdx)%></td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
						<td class="cell_right">提出日</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_MITUMORI_DATE, xIdx)%></td>
					</tr>
					</table>
				</td>
			</tr>
			<%If apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_GYOTAI_NAME, xIdx) <> "" Then%>
			<tr>
				<td colspan="3">
					<table width="100%">
					<%=xMeisaiColGroupHtml%>
					<tr height="20px">
						<td class="cell_right">業態</td>
						<td class="cell_left" width="5px">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_GYOTAI_NAME, xIdx)%></td>
					</tr>
					</table>
				</td>
			</tr>
			<%End If%>
			</table>
		</div>
			<%xBackHeaderKey   = CStr(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_CODE, xIdx))
			  xBackHeaderTitle = CStr(apMeisai_InfoTbl(P_CON_MEISAI_MITUMORI_HEADER_KEY_TITLE, xIdx))%>
		<%Next%>
	</div>
</div>

<%'ページ情報部%>
<div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	<%Call asCreateHtml_Meisai_PageInfo("見積書番号")%>
</div>
<%'選択済商品部%>
<div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	<%Call asCreateHtml_Meisai_SelectedList("見積")%>
</div>
<div style="clear:both;">
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Shohin()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Shohin() 
'*  機能概要	: 明細画面のHTMLを出力する(商品一覧)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6  新規作成 by 神田
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'************************************************************************
	Dim xIdx
	Dim xBackNumber
	Dim xBackHeaderTitle
	Dim xBackHeaderKey
	Dim xCount

	Dim xTanka
	Dim xNouka
	Dim xRieki

	xBackNumber = 0
	xCount      = 0
%>

<%'商品情報部%>
<div class="LargeSegmentBlock FullWidth">
	<%'ヘッダ + 表示切替ボタン%>
	<div class="LargeSegmentTitleHeader">
		<table width="100%">
		<tr>
			<td class="cell_left">
				商品一覧
			</td>
			<td class="cell_right">
				<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="商品一覧の表示を切り替えます">
			</td>
		</tr>
		</table>
	</div>
	<%'表示切替領域%>
	<div id="idLargeSegmentToggleBlock_ShnMeisai" class="LargeSegmentToggleBlock">
	<%'見出し%>
		<div class="LargeSegmentMidashi">
			<%Call asCreateHtml_Meisai_Midashi("商品")%>
		</div>
	<%'商品情報明細%>
	<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
		<%If xBackNumber <> CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DISPLAY_NUM, xIdx)) Then%>
			<%'見積ヘッダー変数リセット
			xBackHeaderKey   = ""
			xBackHeaderTitle = ""%>
		<div class="ShohinMeisaiBlock_<%If CLng(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DISPLAY_NUM, xIdx)) Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
			<table width="100%">
			<colgroup>
				<col width="10%">
				<col width="10%">
				<col width="30%">
				<col width="25%">
				<col width="25%">
			</colgroup>
			<tr>
				<td height="100%" valign="top" rowspan="<%= CLng(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_COUNT, xIdx)) + 1%>">
					<table height="100%">
					<tr>
						<td height="10px">&nbsp;</td>
					</tr>
					<tr>
						<td valign="top" nowrap>
							<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DISPLAY_NUM, xIdx)%>．
						</td>
					</tr>
					</table>
				</td>
				<td>
					<table height="100%">
					<tr>
						<td>
					<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME, xIdx) <> "" Then%>
					<img src="<%= P_CON_IMAGE_ALIAS & apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME, xIdx)%>" onError="this.src='<%= G_CON_IMG_ICON_NOIMAGE%>'" class="ShohinImage">
					<%Else%>
					<img src="<%= G_CON_IMG_ICON_NOIMAGE%>" class="ShohinImage">
					<%End If%>
						</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<colgroup>
						<col width="<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>70px<%Else%>85px<%End If%>">
						<col width="5px">
						<col width="auto">
					</colgroup>
					<tr height="20px">
						<td colspan="3">
						<%If CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)) <> "" Then%>
							<span name="linkMeisaiShohinName" id="linkMeisaiShohinName_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"
							 class="ShohinMeisaiName forLinkText" onclick="afPopupShohinInfo('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx) %>');">
								<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NAME, xIdx)%></span>
						<%Else%>
								<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NAME, xIdx)%>
						<%End If%>
						</td>
					</tr>
					<tr height="20px">
						<td class="cell_right">メーカー名</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_NAME, xIdx)%></td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<colgroup>
						<col width="70px">
						<col width="5px">
						<col width="auto">
					</colgroup>
					<tr height="20px">
						<td class="cell_right">JANコード</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_CODE, xIdx)%></td>
					</tr>
					<tr height="20px">
						<td class="cell_right">規格</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KIKAKU, xIdx)%></td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<colgroup>
						<col width="85px">
						<col width="5px">
						<col width="auto">
					</colgroup>
					<tr height="20px">
						<td class="cell_right">KK商品コード</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx)%></td>
					</tr>
					<tr height="20px">
						<td class="cell_right">入数</td>
						<td class="cell_left">：</td>
						<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IRISU, xIdx)%></td>
					</tr>
					</table>
				</td>
			</tr>
		<%End If%>
		<%xCount = xCount + 1%>

			<tr>
				<td colspan="4">

			<%If CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_TITLE, xIdx)) <> "" _
			     And _
			     ( CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_CODE, xIdx)) <> xBackHeaderKey _
			       Or _
			       CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_TITLE, xIdx)) <> xBackHeaderTitle ) Then%>
				<div class="MitumoriMeisaiHeader">
					<table width="100%" height="100%">
					<tr>
						<td class="cell_left">
						<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_TITLE, xIdx)%>：
						<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_CODE, xIdx)%>&nbsp;
						<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_NAME, xIdx)%>
						</td>
					</tr>
					</table>
				</div>
			<%End If%>

				<div class="MitumoriMeisaiBlockSub_<%If xCount Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
				<table width="100%">
				<colgroup>
					<col width="6%">
					<col width="20%">
					<col width="*">
				</colgroup>
				<tr>
					<td rowspan="3" nowrap>
						<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SELECTED_FLAG, xIdx), "1")%>
						 onclick="afAjax_ReloadSelectedListBlock('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>', this.checked);">
					<%Select Case CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SAIYOU_FLAG, xIdx))%>
						<%Case "1"%>
						<img src="<%= P_CON_IMG_ICON_SAIYOU%>">
						<%Case "2"%>
						<img src="<%= P_CON_IMG_ICON_FUSAIYOU%>">
					<%End Select%>
					</td>
					<td rowspan="3">
						見積書番号：
						<span name="linkMeisaiMitumoriNum" id="linkMeisaiMitumoriNum_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"
						 class="MitumoriNumber forLinkText" onclick="afPopupMitumoriInfo('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_NUM, xIdx) %>');">
							<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_NUM, xIdx)%></span>
					</td>
					<td>
						<table width="100%">
						<colgroup>
							<col width="45px">
							<col width="5px">
							<col width="*">
							<col width="60px">
							<col width="5px">
							<col width="90px">
							<col width="30px">
							<col width="5px">
							<col width="90px">
							<col width="60px">
							<col width="5px">
							<col width="90px">
						</colgroup>
						<tr height="20px">
						<%If IsNull(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TANKA, xIdx)) Or apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TANKA, xIdx) = "" Then
							xTanka = "&nbsp;"
						Else
							xTanka = cfCommaEditing(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TANKA, xIdx), 2)
						End If
						If IsNull(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOUKA, xIdx)) Or apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOUKA, xIdx) = "" Then
							xNouka = "&nbsp;"
						Else
							xNouka = cfCommaEditing(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOUKA, xIdx), 2)
						End If
						If IsNull(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GENKAIRIEKI, xIdx)) Or apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GENKAIRIEKI, xIdx) = "" Then
							xRieki = "&nbsp;"
						Else
							xRieki = cfCommaEditing(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GENKAIRIEKI, xIdx), 2)
						End If%>
							<td class="cell_right">担当者</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TANTOU, xIdx)%></td>
							<td class="cell_right">生販単価</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= xTanka%></td>
							<td class="cell_right">納価</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= xNouka%></td>
							<td class="cell_right">限界利益</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= xRieki%></td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td>
						<table width="100%">
						<colgroup>
							<col width="45px">
							<col width="5px">
							<col width="*">
						<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GYOTAI_NAME, xIdx) = "" Then%>
							<col width="50px">
							<col width="5px">
							<col width="90px">
						<%End If%>
						</colgroup>
						<tr height="20px">
							<td class="cell_right">&nbsp;<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_SAKI, xIdx)%></td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TOKUISAKI_NAME, xIdx)%></td>
						<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GYOTAI_NAME, xIdx) = "" Then%>
							<td class="cell_right">提出日</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_DATE, xIdx)%></td>
						<%End If%>
						</tr>
						</table>
					</td>
				</tr>
				<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GYOTAI_NAME, xIdx) <> "" Then%>
				<tr>
					<td>
						<table width="100%">
						<colgroup>
							<col width="45px">
							<col width="5px">
							<col width="*">
							<col width="50px">
							<col width="5px">
							<col width="90px">
						</colgroup>
						<tr height="20px">
							<td class="cell_right">&nbsp;業態</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_GYOTAI_NAME, xIdx)%></td>
							<td class="cell_right">提出日</td>
							<td class="cell_left">：</td>
							<td class="cell_left"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_DATE, xIdx)%></td>
						</tr>
						</table>
					</td>
				</tr>
				<%End If%>
				</table>
				</div>
				</td>
			</tr>

		<%If xCount = apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MITUMORI_COUNT, xIdx) Then%>
			</table>
		</div>
			<%xCount = 0%>
		<%End If%>
		<%	xBackNumber      = CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DISPLAY_NUM, xIdx))
			xBackHeaderKey   = CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_CODE, xIdx))
			xBackHeaderTitle = CStr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HEADER_KEY_TITLE, xIdx))%>

	<%Next%>
	<%'hidden項目%>
		<input type="hidden" id="idhidMeisaiCheckBoxCount" value="<%= xIdx%>">
	</div>
</div>

<%'ページ情報部%>
<div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	<%Call asCreateHtml_Meisai_PageInfo("商品名")%>
</div>
<%'選択済商品部%>
<div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	<%Call asCreateHtml_Meisai_SelectedList("商品")%>
</div>
<div style="clear:both;">
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_Meisai_Midashi(xMidashiTitle)
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Midashi() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(見出し)
'*  引数		: xMidashiTitle : 見出しタイトル
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<table width="100%">
<tr>
	<td class="cell_left" width="30%">
		<input type="checkbox" id="chkMeisaiChecker"><label for="chkMeisaiChecker">全選択</label>
	</td>
	<td class="cell_center" width="*">
		<table>
		<tr>
			<td>
				<img src="<%= P_CON_IMG_ICON_GOGLE%>">
			</td>
			<td>
				&nbsp;<%= xMidashiTitle%>一覧
			</td>
		</tr>
		</table>
	</td>
	<td class="cell_right" width="30%">
		&nbsp;
	</td>
</tr>
</table>
<%
End Sub
%>



<%
Sub asCreateHtml_Meisai_PageInfo(xMidashiTitle)
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_PageInfo() 
'*  機能概要	: 明細画面のHTMLを出力する(ページ情報)
'*  引数		: xMidashiTitle : 見出しタイトル
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
	Dim xIdx
%>
<div class="LargeSegmentTitleHeader">
	<table width="100%">
	<tr>
		<td class="cell_left">
			ページ情報
		</td>
		<td class="cell_right">
			<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="ﾍﾟｰｼﾞ情報の表示を切り替えます">
		</td>
	</tr>
	</table>
</div>
<div id="idLargeSegmentToggleBlock_PageInfo" class="LargeSegmentToggleBlock">
	<%'見出し + クリアボタン%>
	<div class="LargeSegmentMidashi LargeSegmentMidashi_Gray">
		<table width="100%">
		<tr>
			<td class="cell_right" width="45%"><img src="<%= P_CON_IMG_ICON_HEADER_PAGE%>"></td>
			<td nowrap class="cell_center" width="10%">&nbsp;ページ情報</td>
			<td class="cell_right" width="45%"></td>
		</tr>
		</table>
	</div>
	<%'ページ情報明細%>
	<%For xIdx = 1 To apMeisai_PageCnt%>
	<span name="linkPageJump" id="linkPageJumpA_<%= xIdx%>" class="PageInfoBlock <%If apMeisai_CurrentPage <> xIdx Then%>forLinkText<%End If%>" onclick="afMovePage('<%= xIdx%>');">
		Page<%= xIdx%>.</span>
	<%= xMidashiTitle%>：
	<span name="linkPageJump" id="linkPageJumpB_<%= xIdx%>" class="PageInfoBlock <%If apMeisai_CurrentPage <> xIdx Then%>forLinkText<%End If%>" onclick="afMovePage('<%= xIdx%>');">
		<%= apMeisai_PageTbl(0, xIdx-1)%></span>
	<br>
	<%Next%>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_SelectedList(xTargetName)
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_SelectedList() 
'*  機能概要	: 明細画面のHTMLを出力する(選択済みリスト)
'*  引数		: xTargetName : 選択対象名
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div class="LargeSegmentTitleHeader">
	<table width="100%">
	<tr>
		<td class="cell_left">
			選択済<%= xTargetName%>
		</td>
		<td class="cell_right">
			<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="選択済<%= xTargetName%>の表示を切り替えます">
		</td>
	</tr>
	</table>
</div>
<div id="idLargeSegmentToggleBlock_Selected" class="LargeSegmentToggleBlock">
	<div class="LargeSegmentMidashi LargeSegmentMidashi_Gray">
		<table width="100%">
		<tr>
			<td class="cell_right" width="45%">
				<img src="<%= P_CON_IMG_ICON_HEADER_SELECT%>">
			</td>
			<td class="cell_center" nowrap width="10%">
				&nbsp;選択済<%= xTargetName%>
			</td>
			<td class="cell_right" width="45%">
			</td>
		</tr>
		</table>
	</div>
	<div id="SelectedMeisaiListBlock">
	</div>
</div>
<%
End Sub
%>

<%
Function afFormatTextLength(vText, vLength, vCommaLen)
'************************************************************************
'*  関数名　　　: Function afFormatTextLength()
'*  機能概要　　: 文字列を途中で省略する
'*  引数　　　　: vText     : 文字列
'*  　　　　　　: vLength   : 表示する長さ
'*  　　　　　　: vCommaLen : カンマの数
'*  戻り値　　　: 編集後の文字列
'*  備考　　　　: 
'*  更新履歴　　: Rev12.11.6 新規作成 by 神田
'************************************************************************
Dim xReturnVal
Dim xIdx
Dim xComma
Dim objBASP

	xReturnVal = vText
	If afLenByte(vText) > vLength Then
		'カンマの文字列作成
		xComma = ""
		For xIdx = 1 To vCommaLen
			xComma = xComma & "．"
		Next
		xReturnVal = afLeftByte(vText, vLength) & xComma
	End If

	afFormatTextLength = xReturnVal

End Function
%>

<%
Function afLenByte(ByVal vValue)
'************************************************************************
'*  関数名　　　: Function afLenByte()
'*  機能概要　　: 文字数を取得する(全角・半角混在)
'*  引数　　　　: vValue : 文字列
'*  戻り値　　　: 文字数
'*  備考　　　　: 
'*  更新履歴　　: Rev12.11.6 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xLen
Dim xTemp

	xLen = 0

	For xIdx = 0 To Len(vValue) - 1
		xTemp = Mid(vValue, xIdx + 1, 1)
		If (Asc(xTemp) And &HFF00) = 0 Then
			xLen = xLen + 1
		Else
			xLen = xLen + 2
		End If
	Next

	afLenByte = xLen

End Function
%>

<%
Function afLeftByte(ByVal vValue, ByVal vLength)
'************************************************************************
'*  関数名　　　: Function afLeftByte()
'*  機能概要　　: 指定文字数を左から取得する(全角・半角混在)
'*  引数　　　　: vValue  : 文字列
'*  　　　　　　: vLength : 取得文字数
'*  戻り値　　　: 文字数
'*  備考　　　　: 
'*  更新履歴　　: Rev12.11.6 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xReturn
Dim xLen
Dim xTemp

	xLen = 0
	xReturn = ""

	For xIdx = 0 To Len(vValue) - 1
		xTemp = Mid(vValue, xIdx + 1, 1)
		If (Asc(xTemp) And &HFF00) = 0 Then
			xLen = xLen + 1
			xReturn = xReturn & xTemp
		Else
			xLen = xLen + 2
			xReturn = xReturn & xTemp
		End If
		If xLen >= vLength Then
			Exit For
		End If
	Next

	afLeftByte = xReturn

End Function
%>