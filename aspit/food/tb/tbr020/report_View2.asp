<!-- report_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View2.asp
'*	機能概要		: 勤怠一覧表：HTML出力asp(検索実行結果)
'*	備考			: 
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

Sub asCreateReportHtml_2()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_2
'*	機能概要		: 検索実行結果画面の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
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
			<td width="80px" >年月日</td>
			<td width="10px" >：</td>
			<td width="310px" ><% = apstrNengappiName %><span id="idNengappiNameDetail"></span></td>
	<% If Not(apblnIsTenpo) Then %>
			<td ></td>
			<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
			<td ><% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %></td>
			<td >：</td>
			<td>
			<%	If apstrKigyoName <> "" Then %>
				<% = apstrKigyoName %>
			<%	Else %>
				<span id="lblKigyoName"></span>
			<%	End If %>
			</td>
			<% End If %>
		</tr>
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
	<% End If %>
			<td></td>
			<td><% = apstrHyojiShozokuLabel %></td>
			<td>：</td>
			<td><% = apstrHyojiShozokuName %><span style="width:160px">&nbsp;</span></td>
		</tr>
		<tr height="24px">
			<td width="80px" >部署名</td>
			<td width="10px" >：</td>
			<td width="310px" >
			<%	If apBushoNameListCnt > 2 Then %>
				<select id="selBushoName" class="sel_100per">
					<% Call csMakeTblList(apBushoNameListTbl, apBushoNameListCnt, 0, 1, apBushoNameSelectVal) %>
				</select>
			<%	Else %>
				<span id="lblBushoName"><% = apBushoNameListTbl(1, 1) %></span>
				<input type="hidden" id="selBushoName" value="<% = apBushoNameSelectVal %>" />
			<%	End If %>
			</td>
			<td width="10px" ></td>
			<td width="80px" >管理区分</td>
			<td width="10px" >：</td>
			<td><span title="<% = apstrKanriKbnNameAll %>"><% = apstrKanriKbnName %></span></td>
		</tr>
		<tr height="24px">
			<td>従業員区分</td>
			<td>：</td>
			<td><% = apstrShainKbnName %></td>
			<td></td>
			<td>従業員</td>
			<td>：</td>
			<td>
			<%	If apblnJyugyoinList Then %>
				<select id="selJyugyoinName" class="sel_100per">
					<option value="<% = apJyugyoinSelectVal %>"></option>
				</select>
			<%	Else %>
				<span id="lblJyugyoinName"><% = apstrJyugyoinName %></span>
				<input type="hidden" id="selJyugyoinName" value="" />
			<%	End If %>
			</td>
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
		<div id="idLinkArea">
		<span id="idLinkKintaiNyuryoku" class="forLinkText right nodisp">勤怠入力</span>
		<span id="idLinkKeikokusha" class="forLinkText right nodisp" style="margin-right: 10px;">警告者一覧</span>
		</div>
	</div>
	<%'表示中データの帳票出力用%>
	<div id="divReport" class="clearfix commonArea nodisp"></div>
	<%'明細の中身はAjaxにて%>
	<div id="divMeisaiMain" style="margin-top: 1em;"></div>
</div>
<%'hidden項目 %>
<input type="hidden" name="hidPhase">
<input type="hidden" name="rdoSearchJyoken"		 value="<% = apintSearchJyoken %>">
<input type="hidden" name="selFromY"			 value="<% = apstrFromY %>">
<input type="hidden" name="selFromM"			 value="<% = apstrFromM %>">
<input type="hidden" name="selFromD"			 value="<% = apstrFromD %>">
<input type="hidden" name="selFromD"			 value="<% = apstrFromD %>">
<input type="hidden" name="selToY"				 value="<% = apstrToY %>">
<input type="hidden" name="selToM"				 value="<% = apstrToM %>">
<input type="hidden" name="selToD"				 value="<% = apstrToD %>">
<input type="hidden" name="hidKikanFrom"		 value="<% = apstrKikanFrom %>">
<input type="hidden" name="hidKikanTo"			 value="<% = apstrKikanTo %>">
<input type="hidden" name="selKigyo"			 value="<% = apstrKigyo %>">
<input type="hidden" name="selTenpo"			 value="<% = apstrTenpo %>">
<input type="hidden" name="selBusho"			 value="<% = apstrBusho %>">
<input type="hidden" name="rdoKanriKbnType"		 value="<% = apintKanriKbnType %>">
<input type="hidden" name="selKanriKbn"			 value="<% = apstrKanriKbn %>">
<input type="hidden" name="selKanriKbn1"		 value="<% = apstrKanriKbn1 %>">
<input type="hidden" name="selKanriKbn2"		 value="<% = apstrKanriKbn2 %>">
<input type="hidden" name="selKanriKbn3"		 value="<% = apstrKanriKbn3 %>">
<input type="hidden" name="rdoShowShainKbn"		 value="<% = apintShowShainKbn %>">
<input type="hidden" name="rdoHyojiShozoku"		 value="<% = apintHyojiShozoku %>">
<input type="hidden" name="chkOutTani_Busho"	 value="<% = apintOutTani_Busho %>">
<input type="hidden" name="chkOutTani_KanriKbn"	 value="<% = apintOutTani_KanriKbn %>">
<input type="hidden" name="rdoDakokuSaiHyoji"	 value="<% = apintDakokuSaiHyoji %>">
<input type="hidden" name="chkDakokuNashiHyoji"	 value="<% = apintDakokuNashiHyoji %>">
<input type="hidden" name="rdoMeisaiDakokuHyoji" value="<% = apintMeisaiDakokuHyoji %>">
<input type="hidden" name="rdoJissekiZeroHyoji" value="<% = apintJissekiZeroHyoji %>">
<input type="hidden" name="txtJyugyoin"			 value="<% = apstrJyugyoin %>">
<% If apblnIsTenpo Then %>
<input type="hidden" id="selTenpoName" value="<% = apstrLogonTenpoCd %>" />
<% End If %>
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>