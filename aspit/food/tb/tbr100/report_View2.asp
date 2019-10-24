<!-- report_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View2.asp
'*	機能概要		: 勤怠集計表(部署)：HTML出力asp(検索実行結果)
'*	備考			: 
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************

Sub asCreateReportHtml_2()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_2
'*	機能概要		: 検索実行結果画面の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	If apstrMessage <> "" Then
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
		Exit Sub
	End If
%>
<form action="default.asp" method="post" name="frmMeisai" onsubmit="return false">
<div id="divMeisai">
	<div id="divBtnMovePage" class="clearfix nodisp">
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSubPrevData" alt="前のデータ" class="img_left img_button img_hidden" style="margin-right: 10px;" />
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSubNextData" alt="次のデータ" class="img_left img_button img_hidden" />
	</div>
	<div id="divKensakuInfo" class="divKensakuFrame clearfix commonArea nodisp">
		<table>
		<tbody>
		<tr height="24px">
			<td width="80px">対象期間</td>
			<td width="10px">：</td>
			<td width="310px"><% = apstrKikanName %></td>
		</tr>
		<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
		<tr height="24px">
			<td><% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %></td>
			<td>：</td>
			<td>
			<%	If apintTenpoPageBreakKbn = 0 Then %>
				<% = apstrKigyoName %>
			<%	Else %>
				<span id="lblKigyoName"><% = apstrKigyoName %></span>
			<%	End If %>
			</td>
		</tr>
		<% End If %>
		<% If Not(apblnIsTenpo) And apintTenpoPageBreakKbn = 1 Then %>
		<tr height="24px">
			<td>店舗名</td>
			<td>：</td>
			<td>
			<%	If apTenpoNameListCnt > 1 Then %>
				<select id="selTenpoName" class="sel_100per">
					<% Call csMakeTblList(apTenpoNameListTbl, apTenpoNameListCnt, 0, 1, apTenpoNameSelectVal) %>
				</select>
			<%	Else %>
				<% = apTenpoNameListTbl(1, 0) %>
				<input type="hidden" id="selTenpoName" value="<% = apTenpoNameSelectVal %>" />
			<%	End If %>
			</td>
		</tr>
		<% End If %>
		<tr height="24px">
			<td>従業員区分</td>
			<td>：</td>
			<td><% = apstrShainKbnName %></td>
		</tr>
		</tbody>
		</table>
	</div>
	<div id="divControlArea" class="clearfix commonArea nodisp" style="margin-top: 5px">
		<%'左側%>
		<img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPdf" alt="全データ出力" class="img_left img_button img_nodisp" style="margin-right: 10px;" />
		<img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPdf" alt="選択データ出力" class="img_left img_button img_nodisp" />
		<img src="<% = G_CON_IMG_BTN_DATA_PDF %>" id="imgDataPdf" alt="データ出力" class="img_left img_button img_nodisp" />
		<%'右側%>
		<span id="idLinkTBR040" class="forLinkText right nodisp">勤怠集計表(従業員)</span>
		<span id="idLinkTBR020" class="forLinkText right nodisp" style="margin-right: 10px;">勤怠一覧表</span>
	</div>
	<%'表示中データの帳票出力用%>
	<div id="divReport" class="clearfix commonArea nodisp"></div>
	<%'明細の中身はAjaxにて%>
	<div id="divMeisaiMain" style="margin-top: 1em;"></div>
</div>
<%'hidden項目 %>
<input type="hidden" name="hidPhase">
<input type="hidden" name="hidKikanJyoken"		 value="<% = apintKikanJyoken %>">
<input type="hidden" name="selFromY"			 value="<% = apstrFromY %>">
<input type="hidden" name="selFromM"			 value="<% = apstrFromM %>">
<input type="hidden" name="selFromD"			 value="<% = apstrFromD %>">
<input type="hidden" name="selToY"				 value="<% = apstrToY %>">
<input type="hidden" name="selToM"				 value="<% = apstrToM %>">
<input type="hidden" name="selToD"				 value="<% = apstrToD %>">
<input type="hidden" name="hidKikanFrom"		 value="<% = apstrKikanFrom %>">
<input type="hidden" name="hidKikanTo"			 value="<% = apstrKikanTo %>">
<input type="hidden" name="hidKigyo"			 value="<% = apstrKigyo %>">
<input type="hidden" name="selTenpo"			 value="<% = apstrTenpo %>">
<input type="hidden" name="hidShowShainKbn"		 value="<% = apintShowShainKbn %>">
<input type="hidden" name="hidTenpoPageBreakKbn" value="<% = apintTenpoPageBreakKbn %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>
