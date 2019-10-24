<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_View.asp
'*	機能概要		: 従業員ダウンロード：ダウンロードHTML
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

Sub asCreateDownloadHtml()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml
'*	機能概要		: 従業員ダウンロードの処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xMainCSS
	xMainCSS = TM_CSS
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<title>従業員ダウンロード／アップロード</title>
</head>
<body style="margin:0px; padding:0px;">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tmf670/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:825px;">
	<!--#INCLUDE FILE="../tmf670/title.asp"-->
	</div>

</div>
<div class="divMain">
<%
	'メイン部
	Call asCreateDownloadHtmlMain()
%>
</div>
<%'共通セレクトボックス用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         value="<%= apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" value="<%= Session("wk_ComCd") %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  value="<%= Session("LogonId") %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   value="<%= 9 %>">
<input type="hidden" id="idSelect_Common_KitenDay"     value="<%= apstrKitenDay %>">
<input type="hidden" id="idSelect_Common_FormId"       value="idFrmKensaku">
<%'店舗検索レイヤー用hidden項目 %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="100">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="100">
<%
	'共通使用div読込み用
	Call csCommonDivHtml()
	'店舗検索レイヤー用
	Call csCreateTenpoSearchHtml()
%>
</body>
<%'JavaScript関連全部%>
<%	Call asCreateDownloadJavascript() %>
</html>
<%
End Sub

Sub asCreateDownloadHtmlMain()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtmlMain
'*	機能概要		: 従業員ダウンロードの処理画面メイン部作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xKensakuDisplayStyle
Dim xIdx
	If (apstrPhase = "1" And apstrKensakuDispFlg = "0") Or apstrResultUpload <> "" Then
		xKensakuDisplayStyle = "display:none;"
	Else
		xKensakuDisplayStyle = ""
	End If
	
	If apblnKensakuInitFlg Then
		'検索部
%>
	<div id="divKensaku" align="left" style="width:800px; margin-bottom:10px; <% = xKensakuDisplayStyle %>">
		<form action="default.asp" method="post" name="frmSearch" id="idFrmKensaku" target="_self">
		<div class="divKensakuFrame clearfix">
			<table width="775px" class="tbl_border tbl_radius left">
			<tr>
				<td class="cell_header" width="100px">表示件数</td>
				<td class="cell_field" width="650px">

					<select name="selHyoujiKensuList" class="selNum2">
					<% For xIdx = 5 To 25 Step 5 %>
						<option value="<% = xIdx %>" <% = cfCompareToSelected(10, xIdx) %>><% = xIdx %></option>
					<% Next %>
					</select>件
				</td>
			</tr>
		<%	If apintFcMode = 1 Then %>
			<tr>
				<td class="cell_header">企業名(R)</td>
				<td class="cell_field">
					<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
					</select>
					<%'企業セレクト用hidden項目 %>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<% = apstrKigyo %>">
				</td>
			</tr>
		<%	End If %>
		<%	If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then %>
			<tr>
				<td class="cell_header_search TenpoSearchAreaOpener">
					店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td class="cell_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
					</select>
					<%'店舗セレクト用hidden項目 %>
					<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<% = apstrTenpo %>">
				</td>
			</tr>
		<%	End If %>
			<tr>
				<td class="cell_header">従業員区分</td>
				<td class="cell_field">
					<label for="cbxShain_0">
						<input type="radio" name="cbxShain" id="cbxShain_0" value="0" onclick="rdoShain.value=this.value">
						社員
					</label>
					<label for="cbxShain_1">
						<input type="radio" name="cbxShain" id="cbxShain_1" value="1" onclick="rdoShain.value=this.value">
						ＰＡ
					</label>
					<label for="cbxShain_2">
						<input type="radio" name="cbxShain" id="cbxShain_2" value="2" onclick="rdoShain.value=this.value">
						全員
					</label>
					<input type="hidden" name="rdoShain">
				</td>
			</tr>
			<tr>
				<td class="cell_header" rowspan="3">管理区分</td>
				<td class="cell_field">
					<select id="idKanriKubunSelector" name="selKanriKbn" class="sel_100per">
					</select>
					<%'管理区分セレクト用hidden項目 %>
					<input type="hidden" id="idSelect_KanriKubun_InitValue" name="Select_KanriKubun_InitValue" value="<% = apstrKanriKbn1 %>">
				</td>
			</tr>
			<tr>
				<td class="cell_field">
					<select id="idKanriKubunSelector2" name="selKanriKbn2" class="sel_100per">
					</select>
					<input type="hidden" id="idSelect_KanriKubun_InitValue2" name="Select_KanriKubun_InitValue2" value="<% = apstrKanriKbn2 %>">
				</td>
			</tr>
			<tr>
				<td class="cell_field">
					<select id="idKanriKubunSelector3" name="selKanriKbn3" class="sel_100per">
					</select>
					<input type="hidden" id="idSelect_KanriKubun_InitValue3" name="Select_KanriKubun_InitValue3" value="<% = apstrKanriKbn3 %>">
				</td>
			</tr>
		<%	If apintShoninKbn = "1" Then %>
			<tr>
				<td class="cell_header">本部承認</td>
				<td class="cell_field">
					<label for="cbxShonin_0">
						<input type="radio" name="cbxShonin" id="cbxShonin_0" value="0" onclick="rdoHonbuShonin.value=this.value;">
						未
					</label>
					<label for="cbxShonin_1">
						<input type="radio" name="cbxShonin" id="cbxShonin_1" value="1" onclick="rdoHonbuShonin.value=this.value;">
						済
					</label>
					<label for="cbxShonin_2">
						<input type="radio" name="cbxShonin" id="cbxShonin_2" value="2" onclick="rdoHonbuShonin.value=this.value;">
						全員
					</label>
					<input type="hidden" name="rdoHonbuShonin">
				</td>
			</tr>
		<%	End If %>
			<tr>
				<td class="cell_header">従業員コード</td>
				<td class="cell_field">
					<input type="text" id="txtFrom" name="txtFrom" class="txtNum8" maxlength="8" style="text-align:right"
					 value="<% = apstrShainCdFrom %>" onfocus="this.focus();">
					～
					<input type="text" id="txtTo" name="txtTo" class="txtNum8" maxlength="8" style="text-align:right"
					 value="<% = apstrShainCdTo %>" onfocus="this.focus();">
					<label for="cbxShainCd_0">
						<input type="radio" name="cbxShainCd" id="cbxShainCd_0" value="0" onclick="rdoShainCd.value=this.value;asSetShainToDisabled();">
						値指定
					</label>
					<label for="cbxShainCd_1">
						<input type="radio" name="cbxShainCd" id="cbxShainCd_1" value="1" onclick="rdoShainCd.value=this.value;asSetShainToDisabled();">
						範囲指定
					</label>
					<input type="hidden" id="rdoShainCd" name="rdoShainCd">
				</td>
			</tr>
			<tr>
				<td class="cell_header">退職者</td>
				<td class="cell_field">
					<label for="cbxTaisyoku_0">
						<input type="radio" name="cbxTaisyoku" id="cbxTaisyoku_0" value="0" onclick="rdoTaisya.value=this.value;">
						表示
					</label>
					<label for="cbxTaisyoku_1">
						<input type="radio" name="cbxTaisyoku" id="cbxTaisyoku_1" value="1" onclick="rdoTaisya.value=this.value;">
						非表示
					</label>
					<input type="hidden" name="rdoTaisya">
				</td>
			</tr>
			</table>
			<%'リセットボタン%>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right" style="margin-top: 10px;" onclick="asjSearchReset();" />
	<%	If Not(apintFcMode = 1) Then %>
		<input type="hidden" id="idKigyoSelector" name="selKigyo" value="0">
	<%	End If %>
	<% If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then %>
		<input type="hidden" name="selTenpo"
		 value="<% = cfGetLogonTenpoIndex(apintFcMode, Session("wk_ComCd"), Session("WK_BrcCd"), Session("LogonId"), True) %>">
	<% End If %>
			<input type="hidden" name="hidPhase" value="1" />
			<input type="hidden" name="DownloadFlg" value="0" />
			<input type="hidden" name="hidKensakuDisp" value="0" />
			<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
			%>
		</div>
		</form>
		<!--ｱｯﾌﾟﾛｰﾄﾞ-->
		<form action="default.asp" method="post" name="frmUploadCommand" target="_self">
			<input type="hidden" name="hidPhase" value="1" />
			<input type="hidden" name="DownloadFlg" value="2" />
			<input type="hidden" name="hidKensakuDisp" value="0" />
			<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
			%>
		</form>
		<!--再検索-->
		<form action="default.asp" method="post" name="frmDefault" target="_self">
			<input type="hidden" name="hidPhase" />
			<input type="hidden" name="DownloadFlg" />
			<input type="hidden" name="hidKensakuDisp" />
			<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
			%>
		</form>
	</div>
<%	'検索部終了
	End If
	If apblnMeisaiInitFlg Then
		Select Case apstrDownloadFlg
		Case "1"
		Case "2"
			If apstrPhase = "1" Then
				'アップロード画面表示
				Call asCreateDownloadHtml_Upload()
			End If
		Case Else
			If apstrPhase = "1" Then
				'明細リスト表示
				Call asCreateDownloadHtml_Meisai()
			End If
		End Select
	End If
	
	If apstrMessage <> "" Then
		'メッセージ表示
		Call asMake_MessageHtml(apstrMessage)
	End If
End Sub

Sub asCreateDownloadHtml_Upload()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml_Upload
'*	機能概要		: 従業員ダウンロードの処理画面のアップロード部分作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
	<div id="divMeisai" style="width:800px; padding:0px 135px;">
		<form action="../../common_t/upload.asp" method="post" enctype="multipart/form-data" name="frmUpload" target="_self">
		<div class="clearfix" style="width:420px;margin-top:80px;">
			<table class="tbl_border tbl_radius left">
			<tr>
				<td width="100px" class="cell_header">送信ファイル</td>
				<td class="cell_field">
					<input type="file" id="uploadFile1" name="uploadFile1" style="width:300px" alt="参照">
				</td>
			</tr>
			</table>
			<div class="left" style="width:420px;margin-top:10px;">
				<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" id="reset1" name="resInput" class="img_button img_right" onclick="reset();">
				<img src="<%=G_CON_IMG_BTN_SUB_TRANSMIT%>" alt="送信" id="submit1" name="submit1" class="img_button img_right" onclick="asjChkFileName();">
			</div>
		</div>
		
		<input type="hidden" name="hidKensakuDisp" value="<% = apstrKensakuDispFlg %>" />
		<input type="hidden" name="hidPhase" value="2" />
		<input type="hidden" name="DownloadFlg" value="2" />
		<%
		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
		%>
		</form>
	</div>
<%	
End Sub

Sub asCreateDownloadHtml_Meisai()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml_Upload
'*	機能概要		: 従業員ダウンロードの処理画面の明細リスト部分作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: 2001/05/08 Ver 001 版数を001とする  by 山村
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xIdx
	' 現在ページ
	xPage = aplngRcdNumber/apintHyoujiCnt + 1
	' 総ページ数
	xPageMax = (aplngSearchCnt + apintHyoujiCnt - 1) \ apintHyoujiCnt
	If apintResultFlg = BUTTON_BACK Or apintResultFlg = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintResultFlg = BUTTON_NEXT Or apintResultFlg = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
	<div id="divMeisai" style="width:800px;">
		<div class="divMeisaiFrame">
			<%'ページ制御部%>
			<table>
			<tr>
				<td width="160px">&nbsp</td>
				<td width="95px" class="cell_center">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnBack" name="btnBack" alt="前のデータ" class="img_button"
					 onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td width="10px">&nbsp</td>
				<td width="300px" class="cell_center">
					<table class="tbl_radius tbl_shadow tbl_border" width="100%">
					<tr>
						<td class="cell_header cell_center">
							件数： <strong><% = aplngSearchCnt %></strong> 件
							（
							<select size="1" id="selPage" class="selNum2" onchange="frmChgPage.hidKensakuHoukou.value=2;
							 frmChgPage.hidRcdNumber.value=frmChgPage.selHyoujiKensuList.value*(this.value);
							 frmChgPage.submit();">
								<%	For xIdx = 1 To xPageMax %>
								<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
								<%	Next %>
							</select>
							／<% = xPageMax %>ページ）
						</td>
					</tr>
					</table>
				</td>
				<td width="10px">&nbsp</td>
				<td width="95px" class="cell_center">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnBack" name="btnBack" alt="次のデータ" class="img_button"
					 onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();" style="visibility:<% = xVisibleBtnNext %>;" />
				</td>
				<td width="160px">&nbsp</td>
			</tr>
			</table>
			<%'ページ遷移用%>
			<form action="default.asp" method="post" name="frmChgPage" target="_self">
				<input type="hidden" name="hidPhase" value="1" />
				<input type="hidden" name="DownloadFlg" />
				<input type="hidden" name="hidKensakuDisp" value="<% = apstrKensakuDispFlg %>" />
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="selHyoujiKensuList" value="<% = apintHyoujiCnt %>">
				<input type="hidden" name="hidRcdNumber" value="<% = aplngRcdNumber %>">
				<input type="hidden" name="selKigyo" value="<% = apstrKigyo %>">
				<input type="hidden" name="selTenpo" value="<% = apstrTenpo %>">
				<input type="hidden" name="rdoShain" value="<% = apintShowShainKbn %>">
				<input type="hidden" name="selKanriKbn" value="<% = apstrKanriKbn1 %>">
				<input type="hidden" name="selKanriKbn2" value="<% = apstrKanriKbn2 %>">
				<input type="hidden" name="selKanriKbn3" value="<% = apstrKanriKbn3 %>">
				<input type="hidden" name="rdoHonbuShonin" value="<% = apintHonbuShonin %>">
				<input type="hidden" name="txtFrom" value="<% = apstrShainCdFrom %>">
				<input type="hidden" name="txtTo" value="<% = apstrShainCdTo %>">
				<input type="hidden" name="rdoShainCd" value="<% = apintShainCdKbn %>">
				<input type="hidden" name="rdoTaisya" value="<% = apintTaishokuDisp %>">
				<%
				'セッションチェック用hidden項目
				Call csSessionCheck_hiddenHtml()
				%>
			</form>
			<%'ヘッダ部%>
			<table width="800px" class="tbl_radius tbl_shadow tbl_border">
			<tr height="20px" align="center" class="cell_header">
				<td class="cell_header" width="56px">コード</td>
				<td class="cell_header" width="169px">氏名</td>
				<td class="cell_header" width="26px">区分</td>
				<td class="cell_header" width="70px">新店開始日</td>
				<td class="cell_header" width="115px">店舗名</td>
				<td class="cell_header" width="80px">部署名</td>
				<td class="cell_header" width="115px">新店舗名</td>
				<td class="cell_header" width="80px">新部署名
			</tr>
			</table>
			<%'明細部%>
			<table width="800px" class="tbl_radius tbl_shadow tbl_border">
			<%
				xIdx = 0
				Do until xIdx > ubound(apstrSearchTbl,2)
			%>
			<tr height="20px" align="left" class="cell_field">
				<td class="cell_field cell_right"  width="56px"><% = cfNullToDefault(apstrSearchTbl(0,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_left"   width="169px"><% = cfNullToDefault(apstrSearchTbl(1,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_center" width="26px"><% = cfNullToDefault(apstrSearchTbl(2,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_center" width="70px"><% = afResetDate(apstrSearchTbl(5,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_left"   width="115px"><% = cfNullToDefault(apstrSearchTbl(3,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_left"   width="80px"><% = cfNullToDefault(apstrSearchTbl(4,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_left"   width="115px"><% = cfNullToDefault(apstrSearchTbl(6,xIdx), "&nbsp;") %></td>
				<td class="cell_field cell_left"   width="80px"><% = cfNullToDefault(apstrSearchTbl(7,xIdx), "&nbsp;") %></td>
			</tr>
			<%
					xIdx = xIdx + 1
				Loop
			%>
			</table>
		</div>
	</div>
<%	
End Sub

Function afResetDate(vDateValue, vDefault)
'************************************************************************
'*	関数名			: Function afResetDate
'*	機能概要		: 日付の再セット(9999/99/99)は削除
'*	引数			: vDateValue:元の値
'*					: vDefault:デフォルト値
'*	戻り値			: 元の値、またはデフォルト値
'*	備考			: 9999/99/99の非表示対策
'*	更新履歴		: 2001/11/30 Ver 001 版数を001とする  by 山村
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
	afResetDate = cfIIf(IsNull(vDateValue) Or vDateValue = "" Or vDateValue = "9999/99/99", vDefault, vDateValue)
End Function
%>
