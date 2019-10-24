<!-- config_inputctrl_list_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_inputctrl_list_main.asp
'*	機能概要		: 勤怠入力制御設定一覧画面表示
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 14.10.17 店舗絞り込みレイヤへの対応 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

Const CON_TENPOCD = 0		' 店舗CD
Const CON_TENPONM = 1		' 店舗名称
Const CON_KIGYONM = 2		' 企業名称
Const CON_SHIME = 3			' 締日(店舗単位)
Const CON_SHIME_PA = 4		' PA締日(店舗単位)
Const CON_GETUDOFLG = 5		' 月度
Const CON_GETUDOFLG_PA = 6	' PA月度
Const CON_KBN = 7			' 社員区分(店舗単位)
Const CON_DAY = 8			' 社員日数(店舗単位)
Const CON_DATE = 9			' 社員日付(店舗単位)
Const CON_KBN_PA = 10		' PA区分(店舗単位)
Const CON_DAY_PA = 11		' PA日数(店舗単位)
Const CON_DATE_PA = 12		' PA日付(店舗単位)
Const CON_SHIMEDAY = 13		' 締年月度(企業単位)
Const CON_SHIMEDAY_PA = 14	' PA締年月度(企業単位)
Const CON_KKBN = 15			' 社員区分(企業単位)
Const CON_KDAY = 16			' 社員日数(企業単位)
Const CON_KDATE = 17		' 社員日付(企業単位)
Const CON_KKBN_PA = 18		' PA区分(企業単位)
Const CON_KDAY_PA = 19		' PA日数(企業単位)
Const CON_KDATE_PA = 20		' PA日付(企業単位)


Dim xKensu	'--- 表示件数

Dim xShime
Dim xPAShime
Dim xSyosai
Dim xPASyosai
Dim xSettei				'--- 制御方法
Dim xPASettei			'--- 制御方法(PA)
Dim xOkDay
Dim xPAOkDay
Dim xShimeNextDay
Dim xPAShimeNextDay
Dim xNextDay
Dim xPANextDay
Dim xStartGetudo
Dim xEndGetudo

Dim xPage				'--- 現在ページ
Dim xPageMax			'--- 総ページ数
Dim xKensuInfomation	'--- 件数情報
Dim xVisibleBtnPrev		'--- 前のデータボタン表示スタイル
Dim xVisibleBtnNext		'--- 次のデータボタン表示スタイル
Dim xIdx
DIm xHeaderName




	'■ページ制御部
	'--- 現在ページ
	xPage = clng(apintRcdNum) / clng(apintHyojiKensu) + 1
	'--- 総ページ数
	xPageMax = (clng(aplngInputCtrlCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)
	'--- 件数情報
	xKensuInfomation = "件数：" & aplngInputCtrlCnt & "件 "
	xKensuInfomation = xKensuInfomation & "（ <select id=""selPage_inputCtrl"" class=""selNum2"" onchange=""asjMovePage_inputCtrl(this.value)"">"
	For xIdx = 1 To xPageMax
		If xIdx = xPage Then
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """ selected>" & xIdx & "</option>"
		Else
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """>" & xIdx & "</option>"
		End If
	Next
	xKensuInfomation = xKensuInfomation & "</select> / " & xPageMax & " ﾍﾟｰｼﾞ）"

	'--- ページ遷移ボタン表示制御
	select case apintResult
	case BUTTON_NONE
	'ボタン無し
		xVisibleBtnPrev = "hidden"
		xVisibleBtnNext = "hidden"
	case BUTTON_NEXT
	'次へボタン
		xVisibleBtnPrev = "hidden"
		xVisibleBtnNext = "visible"
	case BUTTON_BACK
	'前へボタン
		xVisibleBtnPrev = "visible"
		xVisibleBtnNext = "hidden"
	case BUTTON_BOTH
	'両ボタン
		xVisibleBtnPrev = "visible"
		xVisibleBtnNext = "visible"
	end select

	
	'--- 修正可能日付ヘッダー表示
	xHeaderName = "修正可能日付【" & Format(now,"yyyy/mm/dd") & " 現在】"
	
%>
<form action="config_inputctrl_list.asp" method="post" name="frmMain_inputCtrl" id="frmMain_inputCtrl" onsubmit="return false">

	<table>
	<tr>
		<td class="cell_header" nowrap>表示件数</td>
		<td class="cell_field" nowrap>
			<select name="selKensu" id="selKensu" size="1" class="selNum3">
				<%	Call csMakeNumberListStep(5, 25, 5, 2, cfZeroFmt(cstr(apintHyojiKensu),2), null, false) %>
			</select>　件
		</td>
		<td style="width:130px">
		<img src="<% = P_CON_IMG_TENPO_SHIBORIKOMI %>" id="btnTenpoShiborikomi" alt="店舗絞り込み" class="img_button img_right"
			onclick="cfOpenPopup('divSearchTenpoArea');" />
		</td>
	</tr>
	</table>
	<br>
	<table width="810px">
	<tr>
		<td width="25%" class="cell_left">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyDestPrev" alt="前のデータ" class="img_button"
			 onclick="asjMovePrevPage_inputCtrl();" style="visibility:<% = xVisibleBtnPrev %>;" />
		</td>
		<td width="50%">
			<table width="100%">
			<tr>
				<td class="cell_header cell_center" nowrap><% = xKensuInfomation %></td>
			</tr>
			</table>
		</td>
		<td width="25%" class="cell_right">
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyDestNext" alt="次のデータ" class="img_button"
			 onclick="asjMoveNextPage_inputCtrl();" style="visibility:<% = xVisibleBtnNext %>;" />
		</td>
	</tr>
	</table>
	<div id="idMeisai_inputCtrl">
	<table id="tblMain" class="tbl_radius tbl_shadow tbl_border"  width="810px">

	<tr>
		<td width="60px" class="cell_header cell_center" nowrap>店舗CD</td>
		<td width="200px" class="cell_header cell_center" nowrap>店　舗　名</td>
		<td width="60px" class="cell_header cell_center" nowrap>締日</td>
		<td width="60px" class="cell_header cell_center" nowrap>区分</td>
		<td width="90px" class="cell_header cell_center" nowrap>制御方法</td>
		<td width="120px" class="cell_header cell_center" nowrap>詳細設定</td>
		<td width="220px" class="cell_header cell_center" nowrap><%= xHeaderName %></td>
	</tr>

	<% '企業基本設定( 店舗CD = 0  OR 店舗絞り込み無し)
	If( CStr(Request("hidTenpoCd")) = "0" Or CStr(Request("hidTenpoCd")) = "" )Then
		select case apstrInputCtrlTbl(CON_KKBN,0)
		case "1"
			xSettei  = "日数指定"
			xSyosai	 = apstrInputCtrlTbl(CON_KDAY,0) & "日"
			xNextDay = Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_KDAY,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=apstrInputCtrlTbl(CON_KDATE,0)
			xNextDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_KDATE,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
		end select 
		%>
		<tr id="divInputCtrlListRow1_0">
			<td class="cell_field sub_cell_header3" nowrap rowspan="2" colspan="3">&nbsp;
				<span class="forLinkText" onclick="asjOpenCtrlSet('<%= agstrKigyoCd %>','0','0');"><%= apstrInputCtrlTbl(CON_KIGYONM,0) %></span>
			</td>
			<td class="cell_field cell_center sub_cell_header3" nowrap>社員</td>
			<!--設定-->
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xSettei%></td>
			<!--設定詳細-->
			<td class="cell_field sub_cell_header3" nowrap><%=xSyosai%></td>
			<td class="cell_field sub_cell_header3" nowrap>&nbsp;</td>
		</tr>
		<%
		select case apstrInputCtrlTbl(CON_KKBN_PA,0)
		case "1"
			xSettei="日数指定"
			xSyosai=apstrInputCtrlTbl(CON_KDAY_PA,0) & "日"
			xPANextDay=Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_KDAY_PA,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=apstrInputCtrlTbl(CON_KDATE_PA,0)
			xPANextDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_KDATE_PA,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
		end select
		%>
		<tr id="divInputCtrlListRow2_0">
			<!-- PA -->
			<td class="cell_field cell_center sub_cell_header3" nowrap>PA</td>
			<!--設定-->
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xSettei%></td>
			<!--設定詳細-->
			<td class="cell_field sub_cell_header3" nowrap><%=xSyosai%></td>
			<td class="cell_field sub_cell_header3" nowrap>&nbsp;</td>
		</tr>
	<%
	End If
	
	If( CStr(Request("hidTenpoCd")) <> "0" Or CStr(Request("hidTenpoCd")) = "" )Then
		for xIdx =0 to ubound(apstrInputCtrlTbl,2)
			' 締日が月末ならば
			if apstrInputCtrlTbl(CON_SHIME,xIdx)="99" then
				xShime="月末"
			else
				xShime=apstrInputCtrlTbl(CON_SHIME,xIdx)
			end if
			' PA締日が月末ならば
			If apstrInputCtrlTbl(CON_SHIME_PA, xIdx) = "99" Then
				xPAShime = "月末"
			Else
				xPAShime = apstrInputCtrlTbl(CON_SHIME_PA, xIdx)
			End If

			' 勤怠締年月度が設定されているならば
			if apstrInputCtrlTbl(CON_SHIMEDAY,xIdx)<>"" then
				' 月度初/月度末を求める
				Call csGetGetudoDate(apstrInputCtrlTbl(CON_SHIMEDAY,xIdx), apstrInputCtrlTbl(CON_SHIME,xIdx), apstrInputCtrlTbl(CON_GETUDOFLG,xIdx), xStartGetudo, xEndGetudo)

				' 取得した月度末の翌日を締日に設定
				xShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
			else
				xShimeNextDay=""
			end if
			' PA勤怠締年月度が設定されているならば
			if apstrInputCtrlTbl(CON_SHIMEDAY_PA,xIdx)<>"" then
				' 月度初/月度末を求める
				Call csGetGetudoDate(apstrInputCtrlTbl(CON_SHIMEDAY_PA,xIdx), apstrInputCtrlTbl(CON_SHIME_PA,xIdx), apstrInputCtrlTbl(CON_GETUDOFLG_PA,xIdx), xStartGetudo, xEndGetudo)

				' 取得した月度末の翌日を締日に設定
				xPAShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
			else
				xPAShimeNextDay=""
			end if

			' 社員に対して区分から制御方法を設定
			select case apstrInputCtrlTbl(CON_KBN,xIdx)
			case "0"
				xSettei="勤怠締日"
				xSyosai="&nbsp;"

				if xShimeNextDay="" then
					xOkDay="&nbsp;"
				else
					xOkDay=xShimeNextDay & " 以降"
				end if
			case "1"
				xSettei="日数指定"
				xSyosai=apstrInputCtrlTbl(CON_DAY,xIdx) & "日"
				xOkDay=Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_DAY,xIdx))+1,now),"yyyy/mm/dd")

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				xOkDay = xOkDay + " 以降"
			case "2"
				xSettei="日付指定"
				xSyosai=apstrInputCtrlTbl(CON_DATE,xIdx)
				xOkDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_DATE,xIdx)),"yyyy/mm/dd")

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				xOkDay = xOkDay + " 以降"
			case else
				xSettei="&nbsp;"
				xSyosai="&nbsp;"
				xOkDay=xNextDay

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				if xOkDay = "" then
					xOkDay = "&nbsp;"
				else
					xOkDay = xOkDay + " 以降"
				end if
			end select

			' PAに対して区分から制御方法を設定
			Select Case apstrInputCtrlTbl(CON_KBN_PA, xIdx)
				Case "0"
					xPASettei="勤怠締日"
					xPASyosai="&nbsp;"
				
					If xPAShimeNextDay = "" Then
						xPAOkDay = "&nbsp;"
					Else
						xPAOkDay = xPAShimeNextDay & "以降"
					End If
				Case "1"
					xPASettei = "日数指定"
					xPASyosai = apstrInputCtrlTbl(CON_DAY_PA, xIdx) & "日"
					xPAOkDay = Format(DateAdd("d", -1*CLng(apstrInputCtrlTbl(CON_DAY_PA, xIdx))+1, now), "yyyy/mm/dd")

					if xPAOkDay < xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					xPAOkDay = xPAOkDay + " 以降"
				Case "2"
					xPASettei = "日付指定"
					xPASyosai = apstrInputCtrlTbl(CON_DATE_PA, xIdx)
					xPAOkDay = Format(DateAdd("d", 1, apstrInputCtrlTbl(CON_DATE_PA, xIdx)), "yyyy/mm/dd")

					if xPAOkDay<xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					xPAOkDay = xPAOkDay + " 以降"
				Case Else
					xPASettei = "&nbsp;"
					xPASyosai = "&nbsp;"
					xPAOkDay = xPANextDay

					if xPAOkDay<xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					if xPAOkDay = "" then
						xPAOkDay = "&nbsp;"
					else
						xPAOkDay = xPAOkDay + " 以降"
					end if
			End Select
		%>
		<tr id="divInputCtrlListRow1_<%= xIdx +1 %>">
			<!--店舗CD-->
			<td class="cell_field cell_right" nowrap  rowspan="2"><%= apstrInputCtrlTbl(CON_TENPOCD,xIdx) %></td>
			<!--店舗名-->
			<td class="cell_field" nowrap rowspan="2">
				<span class="forLinkText" onclick="asjOpenCtrlSet('<%= agstrKigyoCd %>','<% = apstrInputCtrlTbl(CON_TENPOCD,xIdx) %>','<%= xIdx +1 %>');"><%= cfSetSpace(apstrInputCtrlTbl(CON_TENPONM,xIdx)) %></span>
			</td>
			<!--締日-->
			<td class="cell_field cell_center" nowrap><% = xShime %></td>
			<!-- 社員 -->
			<td class="cell_field cell_center" nowrap>社員</td>
			<!--制御方法 -->
			<td class="cell_field cell_center" nowrap><%=xSettei%></td>
			<!--詳細設定-->
			<td class="cell_field" nowrap><%=xSyosai%></td>
			<!--制御日付-->
			<td class="cell_field" nowrap><%=xOkDay%></td>
		</tr>
		<tr id="divInputCtrlListRow2_<%= xIdx +1 %>">
			<!--締日-->
			<td class="cell_field cell_center" nowrap><% = xPAShime %></td>
			<!-- PA -->
			<td class="cell_field cell_center" nowrap>PA</td>
			<!--制御方法 -->
			<td class="cell_field cell_center" nowrap><%=xPASettei%></td>
			<!--詳細設定-->
			<td class="cell_field" nowrap><%=xPASyosai%></td>
			<!--制御日付-->
			<td class="cell_field" nowrap><%=xPAOkDay%></td>
		</tr>
		<% next %>
	<% End If %>

	</table>
	
	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_inputCtrl_list" style="position:absolute; top:400px; left:450px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>
	</div>
		
	<% 'hidden項目 %>
	<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="<% = agstrKigyoCd %>">
	<input type="hidden" name="hidKitenbi" id="hidKitenbi" value="<% = apstrKitenbi %>">
	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>"/>
	<input type="hidden" id="hidTenpoShiborikomiFlg" name="hidTenpoShiborikomiFlg" value="<%=cfNullToDefault(Request("hidTenpoShiborikomiFlg"),0)%>"/>
	<input type="hidden" id="hidName" name="hidName" value="<%=CStr(Request("hidName"))%>"/>
	<input type="hidden" id="hidKeyCd" name="hidKeyCd" value="<%=cfNullToDefault(Request("hidKeyCd"),0)%>"/>
	<input type="hidden" name="hidKensakuHoukou" id="hidKensakuHoukou"	value="<%= apintKensakuHoko %>">	<!--検索方向-->
	<input type="hidden" name="hidRcdNumber"	 id="hidRcdNumber"		value="<%= apintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
	
</form>

<% '【POPUP】勤怠入力制御設定画面 %>
<div id="divConfigInputCtrlSetArea" class="PopupWrapper divConfigInputCtrlSetArea"></div>
<% '【POPUP】店舗検索部 %>
<div id="divSearchTenpoArea" class="PopupWrapper divSearchTenpoArea">
	<%	Call csSearchTenpo_makeHtml("TMF590-3",agstrKigyoCd) %>
</div>
<% '--- 更新後画面表示切替処理エリア %>
<div id="divConfigInputCtrlAfterUpdateArea"></div>

