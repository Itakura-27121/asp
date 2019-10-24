<!-- report_ViewMeisai.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_ViewMeisai.asp
'*	機能概要		: 売上詳細分析：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
'使用する変数
'Dim apstrWorkCreateDate	'ワーク作成日付
'Dim apDataListTbl()		'表示データリスト
'Dim apDataListCnt			'表示データ件数
'Dim apTenpoNameTbl()		'店舗名SELECT用データリスト
'Dim apTenpoNameCnt			'店舗名SELECT用データ件数
'Dim apstrKigyoTenpoCd		'店舗名SELECT初期選択値
'Dim apstrUriageName		'表示条件名称
'Dim apstrUriageName		'表示条件名称
'Dim apstrTouGatsudoName	'対象月度名称
'Dim apstrZenGatsudoName	'前年月度名称
'Dim apintZenExcludeName	'前年除外日名称
'Dim apintTouExcludeName	'当年除外日名称
'Dim apintTouExcludeName	'当年除外日名称
'Dim apstrExWkCreateDate	'対象日ワーク作成日付
'Dim apblnWorkUniticate		'対象期間統一状況
'Dim apstrTouGatsudo		'対象月度
'Dim apstrZenGatsudo		'前年月度


Sub asCreateMeisaiHtml()
'************************************************************************
'*	関数名			: Sub asCreateMeisaiHtml
'*	機能概要		: 売上詳細分析明細エリアのHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xDivWidth
	If Len(apstrZenExcludeName) < 90 And Len(apstrTouExcludeName) < 90 Then
		xDivWidth = "750px"
	Else
		xDivWidth = "auto"
	End If
%>
<div>
	<%	If apTenpoNameCnt > 1 Then %>
	<div id="divBtnMovePage" class="clearfix">
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSubPrevData" alt="前のデータ" class="img_left img_button img_hidden" style="margin-right: 10px;"
		 onclick="asjSubPrevData()" />
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSubNextData" alt="次のデータ" class="img_left img_button img_hidden"
		 onclick="asjSubNextData()" />
	</div>
	<%	End If %>
	<div id="divKensakuInfo" class="divKensakuFrame clearfix" style="width:<% = xDivWidth %>; margin-right: 10px;">
		<table>
		<tbody>
			<tr>
				<td width="90px" nowrap>対象月度</td>
				<td width="10px" nowrap>：</td>
				<td width="340px" nowrap><span id="idTouGatsudoName"><% = apstrTouGatsudoName %></span></td>
				<td width="80px" nowrap>表示条件</td>
				<td width="10px" nowrap>：</td>
				<td width="100px" nowrap><% = apstrUriageName %></td>
			</tr>
			<tr>
				<td width="90px" nowrap>前年対象月度</td>
				<td width="10px" nowrap>：</td>
				<td width="340px" nowrap><span id="idZenGatsudoName"><% = apstrZenGatsudoName %></span></td>
			</tr>
			<%	If Not(apblnIsTenpo) Then %>
			<tr>
				<td width="90px" nowrap>店舗名</td>
				<td width="10px" nowrap>：</td>
				<td width="320px" nowrap>
					<select id="selTenpoName" class="sel_100per" onchange="asjChangeTenpoName()">
						<% Call csMakeTblList(apTenpoNameTbl, apTenpoNameCnt, 0, 1, apstrKigyoTenpoCd) %>
					</select>
				</td>
			</tr>
			<%	End If %>
		</tbody>
		</table>
		<%	If apblnIsTenpo Then %>
		<select id="selTenpoName" class="nodisp">
			<% Call csMakeTblList(apTenpoNameTbl, apTenpoNameCnt, 0, 1, apstrKigyoTenpoCd) %>
		</select>
		<%	End If %>
		<table>
		<tbody>
			<tr>
				<td width="90px" nowrap>前年除外日</td>
				<td width="10px" nowrap>：</td>
				<td nowrap>
					<% = apstrZenExcludeName %>
				</td>
			</tr>
			<tr>
				<td width="90px" nowrap>当年除外日</td>
				<td width="10px" nowrap>：</td>
				<td nowrap>
					<% = apstrTouExcludeName %>
				</td>
			</tr>
		</tbody>
		</table>
	</div>
	<div id="divControlArea" class="clearfix" style="margin-top: 5px">
		<%'左側%>
		<%	If apTenpoNameCnt > 1 Then %>
		<img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPdf" alt="全データ出力" class="img_left img_button" style="margin-right: 10px;"
		 onclick="asjAllDataPdf()" />
		<img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPdf" alt="選択データ出力" class="img_left img_button"
		 onclick="asjSelectDataPdf()" />
		<%	Else %>
		<img src="<% = G_CON_IMG_BTN_DATA_PDF %>" id="imgDataPdf" alt="データ出力" class="img_left img_button"
		 onclick="asjAllDataPdf()" />
		<%	End If %>
	</div>
	<%'帳票用%>
	<div id="divReportMeisai" class="clearfix nodisp"></div>
	<div id="divMeisai" style="margin-top: 1em;">
<%
	Call asCreateMeisaiDetailHtml()
%>
	</div>
	<input type="hidden" id="hidWorkCreateDate" value="<% = apstrWorkCreateDate %>" />
	<input type="hidden" id="hidWorkExWkCreateDate" value="<% = apstrExWkCreateDate %>" />
	<input type="hidden" id="hidWorkUniticate" value="<% = apblnWorkUniticate %>" />
	<input type="hidden" id="hidWorkTouGatsudo" value="<% = apstrTouGatsudo %>" />
	<input type="hidden" id="hidWorkZenGatsudo" value="<% = apstrZenGatsudo %>" />
	<input type="hidden" id="hidWorkUriage" value="<% = apintUriage %>" />
</div>
<%
End Sub


Sub asCreateMeisaiDetailHtml()
'************************************************************************
'*	関数名			: Sub asCreateMeisaiHtml
'*	機能概要		: 売上詳細分析明細エリア詳細部のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<input type="hidden" id="hidWorkTouGatsudoName" value="<% = apstrTouGatsudoName %>" />
<input type="hidden" id="hidWorkZenGatsudoName" value="<% = apstrZenGatsudoName %>" />
<input type="hidden" id="hidWorkKigyoTenpoCd" value="<% = apstrKigyoTenpoCd %>" />
<%
	If apstrMessage <> "" Then
		Call asMake_MessageHtml_Height(apstrMessage, "50px")
		Response.Write "<input type=""hidden"" id=""hidWorkTotalError"" value=""1"" />"
		Exit Sub
	End If
%>
<div class="clearfix" style="width: 850px;">
	<div class="left">
		<div class="fontBold">(＊)の項目は、「<% = apstrUriageName %>」を表示してます。</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="85px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" width="60px" nowrap>項目</td>
			<td class="cell_header cell_center" width="90px" nowrap>売上(千円)(＊)</td>
			<td class="cell_header cell_center" width="75px" nowrap>客数(人)</td>
			<td class="cell_header cell_center" width="75px" nowrap>客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(16, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(17, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(18, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(19, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(20, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(21, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(22, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(23, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(24, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(25, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(26, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(27, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
	<div class="left" style="margin-left: 20px;">
		<div class="fontBold">《曜日別営業日数》</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="45px" />
			<col width="35px" />
			<col width="35px" />
			<col width="35px" />
			<col width="35px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" width="45px">項目</td>
			<td class="cell_header cell_center" width="35px">平日</td>
			<td class="cell_header cell_center" width="35px">土</td>
			<td class="cell_header cell_center" width="35px">日祝</td>
			<td class="cell_header cell_center" width="35px">合計</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(28, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(29, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(30, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(31, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(32, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(33, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(34, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(35, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(36, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(37, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(38, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatNissuu(apDataListTbl(39, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎IN・OUT別</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="2">売上(千円)</td>
			<td class="cell_header cell_center" colspan="2">客数(人)</td>
			<td class="cell_header cell_center" colspan="2">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px">ＩＮ</td>
			<td class="cell_header cell_center" width="75px">ＯＵＴ</td>
			<td class="cell_header cell_center" width="75px">ＩＮ</td>
			<td class="cell_header cell_center" width="75px">ＯＵＴ</td>
			<td class="cell_header cell_center" width="75px">ＩＮ</td>
			<td class="cell_header cell_center" width="75px">ＯＵＴ</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(40, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(41, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(42, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(43, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(44, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(45, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(46, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(47, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(48, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(49, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(50, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(51, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(52, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(53, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(54, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(55, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(56, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(57, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(58, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(59, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(60, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(61, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(62, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(63, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
	<div class="left" style="margin-left: 20px;">
		<div class="fontBold">◎テイクアウト比率</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="45px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center">前 年(%)</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(64, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当 年(%)</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(65, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差(%)</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(66, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎時間帯別</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(67, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(68, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(69, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(70, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(71, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(72, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(73, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(74, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(75, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(76, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(77, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(78, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(79, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(80, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(81, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(82, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(83, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(84, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(85, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(86, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(87, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(88, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(89, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(90, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(91, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(92, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(93, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(94, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(95, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(96, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(97, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(98, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(99, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(100, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(101, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(102, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎時間帯別 IN</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(103, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(104, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(105, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(106, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(107, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(108, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(109, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(110, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(111, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(112, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(113, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(114, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(115, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(116, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(117, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(118, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(119, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(120, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(121, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(122, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(123, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(124, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(125, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(126, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(127, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(128, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(129, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(130, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(131, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(132, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(133, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(134, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(135, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(136, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(137, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(138, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎時間帯別 OUT</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(139, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(140, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(141, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(142, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(143, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(144, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(145, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(146, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(147, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(148, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(149, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(150, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(151, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(152, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(153, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(154, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(155, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(156, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(157, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(158, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(159, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(160, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(161, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(162, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(163, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(164, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(165, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(166, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(167, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(168, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(169, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(170, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(171, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(172, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(173, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(174, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎一人当たり平均皿数 IN</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" width="60px">項目</td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px">全体平均</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(175, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(176, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(177, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(178, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(179, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(180, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(181, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(182, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(183, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(184, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(185, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatRate(apDataListTbl(186, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(187, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(188, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(189, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(190, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
	<div class="left" style="margin-left: 14px;">
		<div class="fontBold">◎一人当たり平均皿単価 IN</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" width="60px">項目</td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px">全体平均</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(191, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(192, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(193, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(194, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(195, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(196, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(197, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(198, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(199, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(200, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(201, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(202, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(203, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(204, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(205, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(206, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)(＊)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(207, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(208, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(209, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(210, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(211, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(212, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(213, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(214, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(215, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(216, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(217, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(218, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(219, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(220, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(221, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(222, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(223, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(224, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(225, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(226, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(227, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(228, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(229, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(230, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(231, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(232, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(233, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(234, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(235, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(236, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(237, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(238, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(239, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(240, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(241, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(242, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 IN・OUT 平均売上</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">平均売上(千円)(＊)</td>
			<td class="cell_header cell_center" colspan="3">IN平均売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">OUT平均売上(千円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(243, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(244, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(245, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(246, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(247, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(248, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(249, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(250, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(251, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(252, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(253, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(254, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(255, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(256, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(257, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(258, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(259, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(260, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(261, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(262, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(263, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(264, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(265, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(266, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(267, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(268, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(269, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(270, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(271, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(272, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(273, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(274, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(275, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(276, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(277, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(278, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 IN</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(279, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(280, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(281, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(282, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(283, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(284, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(285, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(286, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(287, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(288, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(289, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(290, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(291, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(292, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(293, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(294, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(295, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(296, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(297, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(298, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(299, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(300, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(301, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(302, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(303, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(304, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(305, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(306, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(307, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(308, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(309, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(310, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(311, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(312, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(313, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(314, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 OUT</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
			<td class="cell_header cell_center" width="75px">平日</td>
			<td class="cell_header cell_center" width="75px">土</td>
			<td class="cell_header cell_center" width="75px">日祝</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(315, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(316, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(317, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(318, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(319, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(320, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(321, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(322, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(323, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(324, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(325, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(326, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(327, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(328, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(329, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(330, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(331, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(332, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(333, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(334, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(335, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(336, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(337, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(338, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(339, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(340, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(341, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(342, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(343, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(344, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(345, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(346, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(347, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(348, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(349, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(350, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 ＆ 時間帯別　平日</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(351, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(352, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(353, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(354, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(355, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(356, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(357, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(358, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(359, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(360, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(361, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(362, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(363, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(364, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(365, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(366, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(367, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(368, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(369, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(370, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(371, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(372, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(373, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(374, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(375, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(376, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(377, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(378, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(379, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(380, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(381, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(382, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(383, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(384, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(385, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(386, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 ＆ 時間帯別　土</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(387, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(388, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(389, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(390, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(391, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(392, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(393, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(394, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(395, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(396, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(397, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(398, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(399, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(400, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(401, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(402, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(403, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(404, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(405, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(406, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(407, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(408, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(409, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(410, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(411, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(412, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(413, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(414, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(415, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(416, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(417, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(418, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(419, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(420, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(421, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(422, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>
<div class="clearfix" style="margin-top: 15px; width: 850px;">
	<div class="left">
		<div class="fontBold">◎曜日別 ＆ 時間帯別　日祝</div>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<colgroup>
			<col width="60px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
			<col width="75px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2" width="60px">項目</td>
			<td class="cell_header cell_center" colspan="3">売上(千円)</td>
			<td class="cell_header cell_center" colspan="3">客数(人)</td>
			<td class="cell_header cell_center" colspan="3">客単価(円)</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(13, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(14, 0), "&nbsp;") %></td>
			<td class="cell_header cell_center" width="75px"><% = cfNullToDefault(apDataListTbl(15, 0), "&nbsp;") %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(423, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(424, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(425, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(426, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(427, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(428, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(429, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(430, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(431, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">当　年</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(432, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(433, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(434, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(435, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(436, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(437, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(438, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(439, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(440, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">差</td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(441, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(442, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(443, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(444, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(445, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(446, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(447, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(448, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatUriageKingaku(apDataListTbl(449, 0)) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">前年比(%)</td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(450, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(451, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(452, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(453, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(454, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(455, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(456, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(457, 0)) %></td>
			<td class="cell_field cell_right"><% = afFormatZennenRate(apDataListTbl(458, 0)) %></td>
		</tr>
		</tbody>
		</table>
	</div>
</div>

<%
End Sub
%>
