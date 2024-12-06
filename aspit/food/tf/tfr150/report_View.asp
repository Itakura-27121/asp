<!-- report_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View.asp
'*	機能概要		: 小口現金支出一覧表：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*  　　　　		: Rev 24.11.27  V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************

Sub asCreateReportHtml()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml
'*	機能概要		: 小口現金支出一覧表のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xMainCSS
Dim xDivStyle
	xMainCSS = TF_CSS
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivStyle = "width:750px;"
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'タブレットの場合
		xDivStyle = "width:550px;"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'スマートフォンの場合
		xDivStyle = ""
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%	End If %>
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<title><% = apstrTitle %></title>
</head>
<body style="margin:0px; padding:0px;">
<div id="idDivMain"> 
<div class="divHeader">
	
	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tfr150/command.asp"-->
	</div>
	
	<%'タイトル画面%>
	<div class="divTitle" style="<% = xDivStyle %>">
	<!--#INCLUDE FILE="../tfr150/title.asp"-->
	</div>
	
</div>

<div class="divMain" style="<% = xDivStyle %>">
	<div id="divReport" class="clearfix commonArea nodisp"></div>
	<%
	If apblnShowActionBtn Then
		Call asCreateReportHtml_Main()
	Else
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
	End If
	%>
</div>
<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>

<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'共通使用div読込み用
		Call csCommonDivHtml_NoFrame()
		'店舗検索レイヤー用
		Call csCreateTenpoSearchHtml_NoFrame()
	Else
		'共通使用div読込み用
		Call csCommonDivHtml()
		'店舗検索レイヤー用
		Call csCreateTenpoSearchHtml()
	End If
%>
</div>
<%
	'JavaScript関連
	Call asCreateJavascript()
%>
</body>
</html>
<%
End Sub

Sub asCreateReportHtml_Main()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_Main
'*	機能概要		: 検索条件画面の処理画面作成
'*	引数			: なし
'*	備考			: デバイス・ユーザタイプに応じてデザイン切り分け
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
		Call asCreateReportHtml_Main_PC()
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'タブレットの場合
		Call asCreateReportHtml_Main_Mobile()
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'スマートフォンの場合
		Call asCreateReportHtml_Main_Mobile()
	End If
End Sub

Sub asCreateReportHtml_Main_PC()
'*	機能概要: 検索条件画面の処理画面作成(PCの場合)
Dim xFieldColCount
	If apblnIsTenpo Then
		xFieldColCount = 1
	Else
		xFieldColCount = 3
	End If
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<div id="divSearch" class="divKensakuFrame nodisp clearfix" style="margin-bottom: 10px;">
	<% If False Then '幅確認用 %>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<tbody><tr><td class="cell_field">TEST</td></tr></tbody>
	</table>
	<% End If %>
	<% If xFieldColCount = 1 Then %>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<colgroup>
		<col width="80px" />
		<col />
	</colgroup>
	<% Else %>
	<table class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px" />
		<col width="220px" />
		<col width="83px" />
		<col width="270px" />
	</colgroup>
	<% End If %>
	<tbody>
		<tr>
			<td class="cell_header" rowspan="2">対象期間</td>
			<td class="cell_field" colspan="<% = xFieldColCount %>">
				<div id="idKikanJyokenArea">
				<label for="rdoKikanJyoken_0">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_0"
					 value="0" <% = cfCompareToChecked(apintKikanJyoken, 0) %>>単日指定
				</label>
				<label for="rdoKikanJyoken_1">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_1"
					 value="1" <% = cfCompareToChecked(apintKikanJyoken, 1) %>>範囲指定
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="<% = xFieldColCount %>">
				<span id="idTargetKikanArea_From">
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idFromY" name="selFromY" class="txtNum4" maxlength="4" value="<% = apstrFromY %>">年
					<%Else%>
					<select id="idFromY" name="selFromY">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+2), 4, apstrFromY, NULL) %>
					</select>
					年
					<%End If%>
					<select id="idFromM" name="selFromM">
						<% Call csMakeNumberList(1, 12, 2, apstrFromM, NULL) %>
					</select>
					月
					<select id="idFromD" name="selFromD">
						<% Call csMakeNumberList(1, 31, 2, apstrFromD, NULL) %>
					</select>
					日
					<font id="idFromYoubi"></font>&nbsp;
					<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender1');">
					<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				</span>
				<span id="idTargetKikanArea_To">
					～
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idToY" name="selToY" class="txtNum4" maxlength="4" value="<% = apstrToY %>">年
					<%Else%>
					<select id="idToY" name="selToY">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+2), 4, apstrToY, NULL) %>
					</select>
					年
					<%End If%>
					<select id="idToM" name="selToM">
						<% Call csMakeNumberList(1, 12, 2, apstrToM, NULL) %>
					</select>
					月
					<span id="idTargetKikanArea_To_Day">
						<select id="idToD" name="selToD">
							<% Call csMakeNumberList(1, 31, 2, apstrToD, NULL) %>
						</select>
						日
						<font id="idToYoubi"></font>&nbsp;
						<img id="idCalender3" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender3');">
						<img id="idCalender4" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
				</span>
			</td>
		</tr>
		<% If apblnIsTenpo Then %>
		<tr>
			<td class="cell_header">
				科目名
			</td>
			<td class="cell_field">
				<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="5" multiple>
					<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
				</select>
			</td>
		</tr>
		<% Else %>
		<% 		If apintFcMode = 1 Or apintFcMode = 2 Then %>
		<tr>
			<td class="cell_header">
				<% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %>
			</td>
			<td class="cell_field">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				</select>
				<%'企業セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Kigyo_InitValue" value="<% = apstrKigyo %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" value="1">
			</td>
			<td class="cell_header" rowspan="2">
				科目名
			</td>
			<td class="cell_field" rowspan="2">
				<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="6" multiple>
					<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
				</select>
			</td>
		</tr>
		<% 		End If %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_multiselect">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
					<option value="0" selected>選択無し</option>
				</select>
				<%'店舗セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = apstrTenpo %>">
			</td>
			<% If Not(apintFcMode = 1 Or apintFcMode = 2) Then %>
			<td class="cell_header">
				科目名
			</td>
			<td class="cell_field">
				<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="5" multiple>
					<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
				</select>
			</td>
			<% End If %>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header">明細出力</td>
			<td class="cell_field" colspan="<% = xFieldColCount %>">
				<div id="idMeisaiShutsuryokuArea">
				<label for="rdoMeisaiShutsuryoku_0">
					<input type="radio" name="rdoMeisaiShutsuryoku" id="rdoMeisaiShutsuryoku_0"
					 value="0" <% = cfCompareToChecked(apintMeisaiShutsuryoku, 0) %>>無
				</label>
				<label for="rdoMeisaiShutsuryoku_1">
					<input type="radio" name="rdoMeisaiShutsuryoku" id="rdoMeisaiShutsuryoku_1"
					 value="1" <% = cfCompareToChecked(apintMeisaiShutsuryoku, 1) %>>有
				</label>
				</div>
			</td>
		</tr>
		<% If Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header">出力内容</td>
			<td class="cell_field" colspan="<% = xFieldColCount %>">
				<div id="idShutsuryokuNaiyouArea">
				<label for="rdoShutsuryokuNaiyou_1">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_1"
					 value="1" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 1) %>>店舗明細
				</label>
				<label for="rdoShutsuryokuNaiyou_2">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_2"
					 value="2" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 2) %>>総合計
				</label>
				<label for="rdoShutsuryokuNaiyou_3">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_3"
					 value="3" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 3) %>>店舗明細＋総合計
				</label>
				</div>
			</td>
		</tr>
		<% End If %>
	</tbody>
	</table>
	
	<%'リセットボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_button" style="margin-top:5px; float:right;" />
</div>
<%'hidden項目 %>
<input type="hidden" id="hidGatsudoF_Y" value="<% = Left(apstrGatsudoF, 4) %>">
<input type="hidden" id="hidGatsudoF_M" value="<% = Mid(apstrGatsudoF, 6, 2) %>">
<input type="hidden" id="hidGatsudoF_D" value="<% = Right(apstrGatsudoF, 2) %>">
<input type="hidden" id="hidGatsudoT_Y" value="<% = Left(apstrGatsudoT, 4) %>">
<input type="hidden" id="hidGatsudoT_M" value="<% = Mid(apstrGatsudoT, 6, 2) %>">
<input type="hidden" id="hidGatsudoT_D" value="<% = Right(apstrGatsudoT, 2) %>">
<input type="hidden" id="hidSysDate_Y" value="<% = Left(apstrSysDate, 4) %>">
<input type="hidden" id="hidSysDate_M" value="<% = Mid(apstrSysDate, 6, 2) %>">
<input type="hidden" id="hidSysDate_D" value="<% = Right(apstrSysDate, 2) %>">
<% If apintFcMode = 0 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<% = apstrLogonKigyoCd %>">
<% ElseIf apintFcMode = 3 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="0">
<% End If %>
<% If apblnIsTenpo Then %>
<input type="hidden" id="idTenpoSelector" name="selTenpo" value="0">
<input type="hidden" name="rdoShutsuryokuNaiyou" value="1">
<% End If %>

<%'共通セレクトボックス用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         value="<% = apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" value="<% = apstrLogonKigyoCd %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  value="<% = apstrLogonUserId %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   value="<% = apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_KitenDay"     value="<% = apstrGatsudoF %>">
<input type="hidden" id="idSelect_Common_FormId"       value="frmMain">
<%'店舗検索レイヤー用hidden項目 %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="100">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="100">
<%'小口現金科目セレクト用hidden項目 %>
<input type="hidden" id="idSelect_KoguchiGenkinKamoku_FlagNoSelect" value="1">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<div id="divResult">
</div>
<%
End Sub

Sub asCreateReportHtml_Main_Mobile()
'*	機能概要: 検索条件画面の処理画面作成(スマートフォン・タブレットの場合)
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<div id="divSearch" class="divKensakuFrame nodisp clearfix" style="margin-bottom: 10px;">
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<colgroup>
		<col width="80px" />
		<col />
	</colgroup>
	<tbody>
		<tr>
			<td class="cell_header" rowspan="2">対象期間</td>
			<td class="cell_field">
				<div id="idKikanJyokenArea">
				<label for="rdoKikanJyoken_0">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_0"
					 value="0" <% = cfCompareToChecked(apintKikanJyoken, 0) %>>単日指定
				</label>
				<label for="rdoKikanJyoken_1">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_1"
					 value="1" <% = cfCompareToChecked(apintKikanJyoken, 1) %>>範囲指定
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td colspan="1" style="padding:0">
				<table width="100%">
				<tbody>
					<tr id="idTargetKikanArea_From">
						<td class="cell_field" style="border-top:0;border-left:0;border-right:0;">
							<%If Trim(CStr(Session("ComType"))) = "1" Then%>
							<input type="text" id="idFromY" name="selFromY" class="txtNum4" maxlength="4" value="<% = apstrFromY %>">年
							<%Else%>
							<select id="idFromY" name="selFromY">
								<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+2), 4, apstrFromY, NULL) %>
							</select>
							年
							<%End If%>
							<select id="idFromM" name="selFromM">
								<% Call csMakeNumberList(1, 12, 2, apstrFromM, NULL) %>
							</select>
							月
							<select id="idFromD" name="selFromD">
								<% Call csMakeNumberList(1, 31, 2, apstrFromD, NULL) %>
							</select>
							日
							<font id="idFromYoubi"></font>&nbsp;
							<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender1');">
							<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none"><span id="idTargetKikanArea_Span">～</span>
						</td>
					</tr>
					<tr id="idTargetKikanArea_To">
						<td class="cell_field" style="border-bottom:0;border-left:0;border-right:0;">
							<%If Trim(CStr(Session("ComType"))) = "1" Then%>
							<input type="text" id="idToY" name="selToY" class="txtNum4" maxlength="4" value="<% = apstrToY %>">年
							<%Else%>
							<select id="idToY" name="selToY">
								<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+2), 4, apstrToY, NULL) %>
							</select>
							年
							<%End If%>
							<select id="idToM" name="selToM">
								<% Call csMakeNumberList(1, 12, 2, apstrToM, NULL) %>
							</select>
							月
							<span id="idTargetKikanArea_To_Day">
								<select id="idToD" name="selToD">
									<% Call csMakeNumberList(1, 31, 2, apstrToD, NULL) %>
								</select>
								日
								<font id="idToYoubi"></font>&nbsp;
								<img id="idCalender3" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender3');">
								<img id="idCalender4" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
							</span>
						</td>
					</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
		<tr>
			<td class="cell_header">
				<% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %>
			</td>
			<td class="cell_field">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
					<option value="0" selected>選択無し</option>
				</select>
				<%'企業セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Kigyo_InitValue" value="<% = apstrKigyo %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" value="1">
			</td>
		</tr>
		<% End If %>
		<% If Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), "multiple", "") %>>
					<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
					<option value="0" selected>選択無し</option>
					<% End If %>
				</select>
				<%'店舗セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = apstrTenpo %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" value="<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), "1", "0") %>">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header">
				科目名
			</td>
			<td class="cell_field">
				<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), "multiple", "") %>>
					<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header">明細出力</td>
			<td class="cell_field">
				<div id="idMeisaiShutsuryokuArea">
				<label for="rdoMeisaiShutsuryoku_0">
					<input type="radio" name="rdoMeisaiShutsuryoku" id="rdoMeisaiShutsuryoku_0"
					 value="0" <% = cfCompareToChecked(apintMeisaiShutsuryoku, 0) %>>無
				</label>
				<label for="rdoMeisaiShutsuryoku_1">
					<input type="radio" name="rdoMeisaiShutsuryoku" id="rdoMeisaiShutsuryoku_1"
					 value="1" <% = cfCompareToChecked(apintMeisaiShutsuryoku, 1) %>>有
				</label>
				</div>
			</td>
		</tr>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) And Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header">出力内容</td>
			<td class="cell_field">
				<div id="idShutsuryokuNaiyouArea">
				<label for="rdoShutsuryokuNaiyou_1">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_1"
					 value="1" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 1) %>>店舗明細
				</label>
				<label for="rdoShutsuryokuNaiyou_2">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_2"
					 value="2" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 2) %>>総合計
				</label>
				<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "<br />", "") %>
				<label for="rdoShutsuryokuNaiyou_3">
					<input type="radio" name="rdoShutsuryokuNaiyou" id="rdoShutsuryokuNaiyou_3"
					 value="3" <% = cfCompareToChecked(apintShutsuryokuNaiyou, 3) %>>店舗明細＋総合計
				</label>
				</div>
			</td>
		</tr>
		<% End If %>
	</tbody>
	</table>
	
	<%'リセットボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_button" style="margin-top:5px; float:right;" />
</div>
<%'hidden項目 %>
<input type="hidden" id="hidGatsudoF_Y" value="<% = Left(apstrGatsudoF, 4) %>">
<input type="hidden" id="hidGatsudoF_M" value="<% = Mid(apstrGatsudoF, 6, 2) %>">
<input type="hidden" id="hidGatsudoF_D" value="<% = Right(apstrGatsudoF, 2) %>">
<input type="hidden" id="hidGatsudoT_Y" value="<% = Left(apstrGatsudoT, 4) %>">
<input type="hidden" id="hidGatsudoT_M" value="<% = Mid(apstrGatsudoT, 6, 2) %>">
<input type="hidden" id="hidGatsudoT_D" value="<% = Right(apstrGatsudoT, 2) %>">
<input type="hidden" id="hidSysDate_Y" value="<% = Left(apstrSysDate, 4) %>">
<input type="hidden" id="hidSysDate_M" value="<% = Mid(apstrSysDate, 6, 2) %>">
<input type="hidden" id="hidSysDate_D" value="<% = Right(apstrSysDate, 2) %>">
<% If apintFcMode = 0 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<% = apstrLogonKigyoCd %>">
<% ElseIf apintFcMode = 3 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="0">
<% End If %>
<% If apblnIsTenpo Then %>
<input type="hidden" id="idTenpoSelector" name="selTenpo" value="0">
<% End If %>
<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or apblnIsTenpo Then %>
<input type="radio" class="nodisp" name="rdoShutsuryokuNaiyou" value="1" checked>
<% End If %>

<%'共通セレクトボックス用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         value="<% = apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" value="<% = apstrLogonKigyoCd %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  value="<% = apstrLogonUserId %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   value="<% = apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_KitenDay"     value="<% = apstrGatsudoF %>">
<input type="hidden" id="idSelect_Common_FormId"       value="frmMain">
<%'店舗検索レイヤー用hidden項目 %>
<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="0">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="0">
<% Else %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="100">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="100">
<% End If %>
<%'小口現金科目セレクト用hidden項目 %>
<input type="hidden" id="idSelect_KoguchiGenkinKamoku_FlagNoSelect" value="1">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<div id="divResult">
</div>
<%
End Sub

Sub asCreateReportHtml_Detail()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_Detail
'*	機能概要		: 検索実行結果画面の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xHeight
	If apstrMessage <> "" Then
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		If apintFcMode = 1 Or apintFcMode = 2 Then
			If apintKikanJyoken = 0 Then
				xHeight = 100
			Else
				xHeight = 120
			End If
		Else
			If apblnIsTenpo Then
				If apintKikanJyoken = 0 Then
					xHeight = 45
				Else
					xHeight = 65
				End If
			Else
				If apintKikanJyoken = 0 Then
					xHeight = 75
				Else
					xHeight = 95
				End If
			End If
		End If
	End If
%>
<div id="divMeisai">
	
	<div id="divBtnMovePage" class="clearfix nodisp" style="margin-bottom: 5px;">
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSubPrevData" alt="前のデータ" class="img_left img_button img_hidden" style="margin-right: 10px;" />
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSubNextData" alt="次のデータ" class="img_left img_button img_hidden" />
	</div>
	<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
	<div id="divResultHeader" class="divKensakuFrame clearfix commonArea" style="height:<% = xHeight %>px;">
	<% Else %>
	<div id="divResultHeader" class="divKensakuFrame clearfix commonArea">
	<% End If %>
		<table>
		<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
		<colgroup>
			<col width="60px" />
			<col width="5px" />
			<col />
		</colgroup>
		<% Else %>
		<colgroup>
			<col width="80px" />
			<col width="10px" />
			<col width="310px" />
			<col width="80px" />
			<col width="10px" />
			<col />
		</colgroup>
		<% End If %>
		<tbody>
		<tr height="24px">
			<td>対象期間</td>
			<td>：</td>
			<td><% = apstrKikanName %></td>
			<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
		</tr>
		<tr height="24px">
			<% End If %>
			<td>明細出力</td>
			<td>：</td>
			<td><% = apstrMeisaiShutsuryokuName %></td>
		</tr>
		<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
		<tr height="24px">
			<td><% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %></td>
			<td>：</td>
			<td><span id="lblKigyoName"><% = apstrKigyoName %></span></td>
		</tr>
		<% End If %>
		<% If Not(apblnIsTenpo) Then %>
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
		</tbody>
		</table>
	</div>
	<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
	<div id="divControlArea" class="clearfix commonArea nodisp" style="margin-top: 5px">
		<%'左側%>
		<img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPdf" alt="全データ出力" class="img_left img_button img_nodisp" style="margin-right: 10px;" />
		<img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPdf" alt="選択データ出力" class="img_left img_button img_nodisp" />
		<img src="<% = G_CON_IMG_BTN_DATA_PDF %>" id="imgDataPdf" alt="データ出力" class="img_left img_button img_nodisp" />
	</div>
	<%	End If '帳票関連-End If %>
	<%'明細の中身%>
	<div id="divMeisaiMain" style="margin-top: 1em;">
	<% Call asCreateReportHtml_Meisai() %>
	</div>
</div>
<%'hidden項目 %>
<input type="hidden" id="report_search_Ajax_Result" value="true">
<input type="hidden" id="report_search_Ajax_SessionId" value="<% = apstrSessionId %>">
<input type="hidden" id="report_search_Ajax_CreateDate" value="<% = apstrCreateDate %>">
<input type="hidden" id="report_search_Ajax_MeisaiShutsuryoku" value="<% = apintMeisaiShutsuryoku %>">
<input type="hidden" id="report_search_Ajax_ShutsuryokuNaiyou" value="<% = apintShutsuryokuNaiyou %>">
<%
End Sub

Sub asCreateReportHtml_Meisai()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_Meisai
'*	機能概要		: 検索実行結果画面の明細部分作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*  　　　　		: Rev 24.11.27  V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xNengappi	'購入日
Dim xNengappiBk	'購入日
Dim xKamoku		'科目名
Dim xKamokuBk	'科目名
Dim xHinmoku	'品目
Dim xKingaku	'購入金額
Dim xKingakuSumKamoku               '購入金額・科目計
Dim xKingakuSumKamokuHyojun         '購入金額・科目計 標準
Dim xKingakuSumKamokuKeigen         '購入金額・科目計 軽減
Dim xKingakuSumKamokuSonota         '購入金額・科目計 その他
Dim xKingakuSumKamokuSentakuNasi    '購入金額・科目計 選択無し
Dim xKingakuSumTempo                '購入金額・店舗計
Dim xKingakuSumTempoHyojun  	    '購入金額・店舗計 標準
Dim xKingakuSumTempoKeigen          '購入金額・店舗計 軽減
Dim xKingakuSumTempoSonota          '購入金額・店舗計 その他
Dim xKingakuSumTempoSentakuNasi	    '購入金額・店舗計 選択無し
Dim xBreakKamokuFlg
Dim xTotalColCount
Dim xIdx
Dim xTaxRate '消費税率
Dim xHeaderKonyuKingaku '購入金額ヘッダー
	If apintMeisaiShutsuryoku = 1 Then
		xTotalColCount = 4
	Else
		xTotalColCount = 2
	End If

    xKingakuSumKamoku = 0
    xKingakuSumKamokuHyojun = 0
    xKingakuSumKamokuKeigen = 0
    xKingakuSumKamokuSonota = 0
    xKingakuSumKamokuSentakuNasi = 0
    
    xKingakuSumTempo = 0
    xKingakuSumTempoHyojun = 0
    xKingakuSumTempoKeigen = 0
    xKingakuSumTempoSonota = 0
    xKingakuSumTempoSentakuNasi = 0

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xHeaderKonyuKingaku = "購入金額<br>(税込)"
	Else
		xHeaderKonyuKingaku = "購入金額(税込)"
	End If
%>
	<div id="divReportMeisai" class="clearfix" style="margin-top: 5px; margin-bottom: 5px;">
		<%
		If apMeisaiDataListCnt > 0 Then
		%>
		<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<colgroup>
			<col width="80px" />
			<col />
			<% If apintMeisaiShutsuryoku = 1 Then %>
			<col />
			<% End If %>
			<col width="70px" />
		</colgroup>
		<tbody>
			<tr>
				<td class="cell_header cell_center" nowrap>購入日</td>
				<td class="cell_header cell_center" nowrap>科目名</td>
				<% If apintMeisaiShutsuryoku = 1 Then %>
				<td class="cell_header cell_center" nowrap>品目</td>
				<td class="cell_header cell_center" nowrap>消費税率</td>
				<td class="cell_header cell_center" nowrap><%= xHeaderKonyuKingaku %></td>
				<% Else %>
				<td class="cell_header cell_center" nowrap>購入金額</td>
				<% End If %>
			</tr>
		<%
			For xIdx = 0 To UBound(apMeisaiDataListTbl, 2)
				If xKamokuBk = apMeisaiDataListTbl(11, xIdx) & ":" & apMeisaiDataListTbl(12, xIdx) Then
					xKamoku = ""
				Else
					xKamoku = apMeisaiDataListTbl(11, xIdx) & ":" & apMeisaiDataListTbl(12, xIdx)
					xNengappiBk = ""
				End If
				If xNengappiBk = apMeisaiDataListTbl(8, xIdx) Then
					xNengappi = ""
				Else
					xNengappi = apMeisaiDataListTbl(8, xIdx)
				End If
				xHinmoku = apMeisaiDataListTbl(13, xIdx)
				xKingaku = apMeisaiDataListTbl(14, xIdx)

                If apintMeisaiShutsuryoku = 1 Then
                    Select Case apMeisaiDataListTbl(17, xIdx) '消費税率区分
                    Case "0" '選択無し
                        xTaxRate = "選択無し"
                        xKingakuSumKamokuSentakuNasi = xKingakuSumKamokuSentakuNasi + CCur(xKingaku)
                        xKingakuSumTempoSentakuNasi = xKingakuSumTempoSentakuNasi + CCur(xKingaku)
                    Case "1" '標準
                        xTaxRate = "標準"
                        xKingakuSumKamokuHyojun = xKingakuSumKamokuHyojun + CCur(xKingaku)
                        xKingakuSumTempoHyojun = xKingakuSumTempoHyojun + CCur(xKingaku)
                    Case "2" '軽減
                        xTaxRate = "軽減"
		                xKingakuSumKamokuKeigen = xKingakuSumKamokuKeigen + CCur(xKingaku)
                        xKingakuSumTempoKeigen = xKingakuSumTempoKeigen + CCur(xKingaku)
                    Case "3" 'その他
                        xTaxRate = "その他"
                        xKingakuSumKamokuSonota = xKingakuSumKamokuSonota + CCur(xKingaku)
                        xKingakuSumTempoSonota = xKingakuSumTempoSonota + CCur(xKingaku)
                    End Select
                Else
                    xKingakuSumKamoku = xKingakuSumKamoku + CCur(xKingaku)
                    xKingakuSumTempo = xKingakuSumTempo + CCur(xKingaku)
                End If
		%>
			<tr>
				<td class="cell_field cell_center" nowrap>
					<% = xNengappi %>
				</td>
				<td class="cell_field cell_left" <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "nowrap", "style=""word-break:break-all;""") %>>
					<% = xKamoku %>
				</td>
				<% If apintMeisaiShutsuryoku = 1 Then %>
				<td class="cell_field cell_left" <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "nowrap", "style=""word-break:break-all;""") %>>
					<% = xHinmoku %>
				</td>
				<td class="cell_field cell_left" <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "nowrap", "style=""word-break:break-all;""") %>>
					<% = xTaxRate %>
				</td>
				<% End If %>
				<td class="cell_field cell_right" nowrap>
					<% = FormatNumber(xKingaku, 0, -1, 0, -1) %>
				</td>
			</tr>
		<%
				xNengappiBk = apMeisaiDataListTbl(8, xIdx)
				xKamokuBk = apMeisaiDataListTbl(11, xIdx) & ":" & apMeisaiDataListTbl(12, xIdx)
				If xIdx = UBound(apMeisaiDataListTbl, 2) Then
					xBreakKamokuFlg = True
				Else
					xBreakKamokuFlg = (xKamokuBk <> apMeisaiDataListTbl(11, xIdx + 1) & ":" & apMeisaiDataListTbl(12, xIdx + 1))
				End If
				If xBreakKamokuFlg Then
		%>
        <% If apintMeisaiShutsuryoku = 1 Then %>
            <tr>
                <td class="cell_field cell_field_sum1 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">科目計 標準税率</td>
                <td class="cell_field cell_field_sum1 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumKamokuHyojun, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum1 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">科目計 軽減税率</td>
                <td class="cell_field cell_field_sum1 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumKamokuKeigen, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum1 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">科目計 その他</td>
                <td class="cell_field cell_field_sum1 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumKamokuSonota, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum1 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">科目計 選択無し</td>
                <td class="cell_field cell_field_sum1 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumKamokuSentakuNasi, 0, -1, 0, -1) %>
                </td>
            </tr>
        <% Else %>
            <tr>
                <td class="cell_field cell_field_sum1 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">科目計</td>
                <td class="cell_field cell_field_sum1 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumKamoku, 0, -1, 0, -1) %>
                </td>
            </tr>
        <% End If %>
        <%
                    xKingakuSumKamoku = 0
                    xKingakuSumKamokuHyojun = 0
                    xKingakuSumKamokuKeigen = 0
                    xKingakuSumKamokuSonota = 0
                    xKingakuSumKamokuSentakuNasi = 0
                End If
            Next
        %>
        <% If apintMeisaiShutsuryoku = 1 Then %>
            <tr>
                <td class="cell_field cell_field_sum2 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">店舗計 標準税率</td>
                <td class="cell_field cell_field_sum2 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumTempoHyojun, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum2 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">店舗計 軽減税率</td>
                <td class="cell_field cell_field_sum2 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumTempoKeigen, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum2 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">店舗計 その他</td>
                <td class="cell_field cell_field_sum2 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumTempoSonota, 0, -1, 0, -1) %>
                </td>
            </tr>
            <tr>
                <td class="cell_field cell_field_sum2 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">店舗計 選択無し</td>
                <td class="cell_field cell_field_sum2 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumTempoSentakuNasi, 0, -1, 0, -1) %>
                </td>
            </tr>
        <% Else %>
            <tr>
                <td class="cell_field cell_field_sum2 cell_right" style="font-weight: bold;" colspan="<% = xTotalColCount %>">店舗計</td>
                <td class="cell_field cell_field_sum2 cell_right" nowrap>
                    <% = FormatNumber(xKingakuSumTempo, 0, -1, 0, -1) %>
                </td>
            </tr>
        <% End If %>
		</tbody>
		</table>
		<%
		End If
		%>
	</div>
<%'hidden項目 %>
<input type="hidden" id="report_searchPage_Ajax_Result" value="true">
<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
<input type="hidden" id="report_searchPage_Ajax_KigyoName" value="<% = apstrKigyoName %>">
<% End If %>
<input type="hidden" id="report_searchPage_Ajax_TenpoName" value="<% = apTenpoNameSelectVal %>">
<input type="hidden" id="report_searchPage_Ajax_ButtonPrevVisible" value="<% = cfIIf(apblnButtonPrevVisible, "visible", "hidden") %>">
<input type="hidden" id="report_searchPage_Ajax_ButtonNextVisible" value="<% = cfIIf(apblnButtonNextVisible, "visible", "hidden") %>">
<%
End Sub
%>
