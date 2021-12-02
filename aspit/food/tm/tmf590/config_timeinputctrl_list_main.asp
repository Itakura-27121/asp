<!-- config_timeinputctrl_list_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>

<%
'************************************************************************
'*  ファイル名  : config_timeinputctrl_list_main.asp
'*  機能概要    : 勤怠入力制御設定一覧画面表示
'*  備考        : 
'*  更新履歴    : Rev 11.12.14 新規作成 by 高木
'*              : Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*              : Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ削除項目の追加 by 藤本
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No24 by 吉村
'************************************************************************
'/*
'	■定数宣言
'*/
Const CON_TENPOCD				= 0		' 店舗CD
Const CON_TENPONM				= 1		' 店舗名称
Const CON_KIGYONM				= 2		' 企業名称
'/* 店舗設定 */
Const CON_STAFF					= 3		' 従業員表示区分
Const CON_STAFFNINSYO			= 4		' 個人認証方式ﾌﾗｸﾞ
Const CON_IN_SHOP_BTN_NM		= 5		' 入店ﾎﾞﾀﾝ名称
Const CON_OUT_SHOP_BTN_NM		= 6		' 退店ﾎﾞﾀﾝ名称
Const CON_IN_SHOP_BTN_KBN		= 7		' 入店ﾎﾞﾀﾝ表示区分
Const CON_OUT_SHOP_BTN_KBN		= 8		' 退店ﾎﾞﾀﾝ表示区分
Const CON_COUNT1_VIEW_KBN		= 9		' ｶｳﾝﾄ1表示区分
Const CON_COUNT2_VIEW_KBN		= 10	' ｶｳﾝﾄ2表示区分
Const CON_COUNT3_VIEW_KBN		= 11	' ｶｳﾝﾄ3表示区分
Const CON_WEBSCREENSIZE_KBN		= 12	' WEB画面ｻｲｽﾞ区分
'/* 企業設定 */
Const CON_K_STAFF				= 13	' 従業員表示区分
Const CON_K_STAFFNINSYO			= 14	' 個人認証方式ﾌﾗｸﾞ
Const CON_K_IN_SHOP_BTN_NM		= 15	' 入店ﾎﾞﾀﾝ名称
Const CON_K_OUT_SHOP_BTN_NM		= 16	' 退店ﾎﾞﾀﾝ名称
Const CON_K_IN_SHOP_BTN_KBN		= 17	' 入店ﾎﾞﾀﾝ表示区分
Const CON_K_OUT_SHOP_BTN_KBN	= 18	' 退店ﾎﾞﾀﾝ表示区分
Const CON_K_COUNT1_VIEW_KBN		= 19	' ｶｳﾝﾄ1表示区分
Const CON_K_COUNT2_VIEW_KBN		= 20	' ｶｳﾝﾄ2表示区分
Const CON_K_COUNT3_VIEW_KBN		= 21	' ｶｳﾝﾄ3表示区分
Const CON_K_WEBSCREENSIZE_KBN	= 22	' WEB画面ｻｲｽﾞ区分

Const CON_FCOwnerCD				= 23	' FCｵｰﾅｰ企業CD

Const CON_JOMON_PASSWORD		= 24
Const CON_K_JOMON_PASSWORD		= 25

Const CON_MAX_COL				= 25	' 項目数	

'/*
'	■変数宣言
'*/
Dim xKensu					'--- 表示件数

Dim xStaff					'-- 従業員表示区分
Dim xStaffNinsyo			'-- 個人認証方式ﾌﾗｸﾞ
Dim xInShopBtnNm			'-- 入店ﾎﾞﾀﾝ名称
Dim xOutShopBtnNm       	'-- 退店ﾎﾞﾀﾝ名称
Dim xInShopBtnKbn       	'-- 入店ﾎﾞﾀﾝ表示区分
Dim xOutShopBtnKbn      	'-- 退店ﾎﾞﾀﾝ表示区分
Dim xCount1ViewKbn      	'-- ｶｳﾝﾄ1表示区分
Dim xCount2ViewKbn      	'-- ｶｳﾝﾄ2表示区分
Dim xCount3ViewKbn      	'-- ｶｳﾝﾄ3表示区分
Dim xWebScreenSizeKbn   	'-- WEB画面ｻｲｽﾞ区分
Dim xJyomonPassword			'-- 静紋ﾊﾟｽﾜｰﾄﾞ
Dim xJyomonPasswordVisible	'-- 静紋ﾊﾟｽﾜｰﾄﾞﾎﾞﾀﾝ表示/非表示

Dim xCol_BtnNmView			'-- ボタン名称／表示（入店）
Dim xCol_CountView			'-- カウント表示
Dim xFCOwnerKigyoCD			'-- FCｵｰﾅｰ企業CD（設定がなければﾛｸﾞｲﾝ企業CD）

Dim xheight

Dim xPage				'--- 現在ページ
Dim xPageMax			'--- 総ページ数
Dim xKensuInfomation	'--- 件数情報
Dim xVisibleBtnPrev		'--- 前のデータボタン表示スタイル
Dim xVisibleBtnNext		'--- 次のデータボタン表示スタイル
Dim xIdx




	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "cfConnectDatabase(config_timeinputctrl_list_main.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Response.End()
	End If
	
	'■ページ制御部
	'--- 現在ページ
	xPage = clng(apintRcdNum) / clng(apintHyojiKensu) + 1
	'--- 総ページ数
	xPageMax = (clng(aplngTimeInputCtrlCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)
	'--- 件数情報
	xKensuInfomation = "件数：" & aplngTimeInputCtrlCnt & "件 "
	xKensuInfomation = xKensuInfomation & "（ <select id=""selPage_timeInputCtrl"" class=""selNum2"" onchange=""asjMovePage_timeInputCtrl(this.value)"">"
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
			
%>
<form action="default.asp" method="post" name="frmMain_timeInputCtrl" id="frmMain_timeInputCtrl" onsubmit="return false">
	
	<div id="idMeisai_timeInputCtrl">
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
	<table width="1050px">
	<tr>
		<td width="25%" class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyDestPrev" alt="前のデータ" class="img_button"
			 onclick="asjMovePrevPage_timeInputCtrl();" style="visibility:<% = xVisibleBtnPrev %>;" />
		</td>
		<td width="50%">
			<table width="100%">
			<tr>
				<td class="cell_header cell_center" nowrap><% = xKensuInfomation %></td>
			</tr>
			</table>
		</td>
		<td width="25%" class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyDestNext" alt="次のデータ" class="img_button"
			 onclick="asjMoveNextPage_timeInputCtrl();" style="visibility:<% = xVisibleBtnNext %>;" />
		</td>
	</tr>
	</table>
	<table id="tblMain" class="tbl_radius tbl_shadow tbl_border"  width="1210px">

	<tr>
		<td width="60px" class="cell_header cell_center" nowrap>店舗CD</td>
		<td width="300px" class="cell_header cell_center" nowrap>店　舗　名</td>
		<td width="80px" class="cell_header cell_center" nowrap>従業員選択</td>
		<td width="110px" class="cell_header cell_center" nowrap>個人認証方式</td>
		<td width="*" class="cell_header cell_center" nowrap>ボタン名称／表示</td>
		<td width="120px" class="cell_header cell_center" nowrap>カウント表示</td>
		<td width="120px" class="cell_header cell_center" nowrap>WEB画面サイズ</td>
		<% If( CStr(Session("ComType")) = CON_ASPIT )Then %>
		<td class="cell_header cell_center" colspan="2" nowrap>静紋認証パスワード</td>
		<% Else %>
		<td width="120px" class="cell_header cell_center" nowrap>静紋認証パスワード</td>
		<% End If%>
	</tr>

	<% '企業基本設定( 店舗CD = 0  OR 店舗絞り込み無し)
	If( CStr(Request("hidTenpoCd")) = "0" Or CStr(Request("hidTenpoCd")) = "" )Then
		xIdx = 0
		
		'--- 従業員選択
		select case apstrTimeInputCtrlTbl(CON_K_STAFF,xIdx)
		case "1"
			xStaff = "一覧"
		case else
			xStaff = "入力"
		end select
		
		'--- 個人認証方式
		select case apstrTimeInputCtrlTbl(CON_K_STAFFNINSYO,xIdx)
		case "1"
			xStaffNinsyo = "パスワード"
		case "2"
			xStaffNinsyo = "静紋"
		case "3"
			xStaffNinsyo = "静紋（常時）"
		case else
			xStaffNinsyo = "なし"
		end select
		
		'--- 入店ボタン名称
		if isnull(apstrTimeInputCtrlTbl(CON_K_IN_SHOP_BTN_NM,xIdx)) or apstrTimeInputCtrlTbl(CON_K_IN_SHOP_BTN_NM,xIdx) = "" then
			xInShopBtnNm = "入店："
		else	
			xInShopBtnNm = "入店：" & apstrTimeInputCtrlTbl(CON_K_IN_SHOP_BTN_NM,xIdx) & " ／ "
		end if
		
		'--- 入店ボタン表示
		select case apstrTimeInputCtrlTbl(CON_K_IN_SHOP_BTN_KBN,xIdx)
		case "0"
			xInShopBtnKbn = "非表示"
		case else
			xInShopBtnKbn = "表示"
		end select
		
		'--- 退店ボタン名称
		if isnull(apstrTimeInputCtrlTbl(CON_K_OUT_SHOP_BTN_NM,xIdx)) or apstrTimeInputCtrlTbl(CON_K_OUT_SHOP_BTN_NM,xIdx) = "" then
			xOutShopBtnNm = "退店："
		else	
			xOutShopBtnNm = "退店：" & apstrTimeInputCtrlTbl(CON_K_OUT_SHOP_BTN_NM,xIdx) & " ／ "
		end if
		
		'--- 退店ボタン表示
		select case apstrTimeInputCtrlTbl(CON_K_OUT_SHOP_BTN_KBN,xIdx)
		case "0"
			xOutShopBtnKbn = "非表示"
		case else
			xOutShopBtnKbn = "表示"
		end select
		
		'■カウント表示名称の設定取得
		xFCOwnerKigyoCD = 0
		if Not(afGetCountNmData(agstrKigyoCd,xFCOwnerKigyoCD)) then
			Redim apstrCountNmTbl(2,0)
			apstrCountNmTbl(0,0) = "(カウント１)"
			apstrCountNmTbl(1,0) = "(カウント２)"
			apstrCountNmTbl(2,0) = "(カウント３)"
		end if
		
		'--- カウント1表示
		select case apstrTimeInputCtrlTbl(CON_K_COUNT1_VIEW_KBN,xIdx)
		case "0"
			xCount1ViewKbn = apstrCountNmTbl(0,0) & "：非表示"
		case else
			xCount1ViewKbn = apstrCountNmTbl(0,0) & "：表示"
		end select
		
		'--- カウント2表示
		select case apstrTimeInputCtrlTbl(CON_K_COUNT2_VIEW_KBN,xIdx)
		case "0"
			xCount2ViewKbn = apstrCountNmTbl(1,0) & "：非表示"
		case else
			xCount2ViewKbn = apstrCountNmTbl(1,0) & "：表示"
		end select
		
		'--- カウント3表示
		select case apstrTimeInputCtrlTbl(CON_K_COUNT3_VIEW_KBN,xIdx)
		case "0"
			xCount3ViewKbn = apstrCountNmTbl(2,0) & "：非表示"
		case else
			xCount3ViewKbn = apstrCountNmTbl(2,0) & "：表示"
		end select
		
		'--- WEB画面サイズ
		select case apstrTimeInputCtrlTbl(CON_K_WEBSCREENSIZE_KBN,xIdx)
		case "1"
			xWebScreenSizeKbn = "800×600"
		case else
			xWebScreenSizeKbn = "標準（1200×800）"
		end select
		'--- 静紋パスワード
		if( ISNULL(apstrTimeInputCtrlTbl(CON_K_JOMON_PASSWORD,xIdx)) = False AND apstrTimeInputCtrlTbl(CON_K_JOMON_PASSWORD,xIdx) <> "" )Then
			xJyomonPassword = CStr(apstrTimeInputCtrlTbl(CON_K_JOMON_PASSWORD,xIdx))
			xJyomonPasswordVisible = "Visible"
		else
			xJyomonPassword = ""
			xJyomonPasswordVisible = "hidden"
		end if

		%>
		<tr id="divTimeInputCtrlListRow_0">
			<td class="cell_field sub_cell_header3" nowrap style="height:45px" colspan="2">&nbsp;
				<span class="forLinkText" onclick="asjOpenTimeCtrlSet('<%= agstrKigyoCd %>','0','0','<%= xFCOwnerKigyoCD %>');"><%= apstrTimeInputCtrlTbl(CON_KIGYONM,0) %></span>
			</td>
			<%	
			%>
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xStaff%></td>
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xStaffNinsyo%></td>
			<td class="cell_field sub_cell_header3" nowrap><%=xInShopBtnNm & xInShopBtnKbn%><br><%=xOutShopBtnNm & xOutShopBtnKbn%></td>
			<td class="cell_field sub_cell_header3" nowrap><%=xCount1ViewKbn%><br><%=xCount2ViewKbn%><br><%=xCount3ViewKbn%></td>
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xWebScreenSizeKbn%></td>
			<% If( CStr(Session("ComType")) = CON_ASPIT )Then %>
				<td class="cell_field cell_center sub_cell_header3" nowrap><span id="strPassword_0"><% = xJyomonPassword %></span></td>
				<td class="cell_field cell_center sub_cell_header3" nowrap>
				<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_0" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
							class="img_button" style="visibility:<% = xJyomonPasswordVisible %>;" onclick="asPassDel(<%=agstrKigyoCd%>,0);"  />
				</td>
			<% ElseIf( CStr(Session("ComType")) = CON_HONBU )Then %>
				<td class="cell_field cell_center sub_cell_header3" nowrap>
				<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_0" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
							class="img_button" style="visibility:<% = xJyomonPasswordVisible %>;" onclick="asPassDel(<%=agstrKigyoCd%>,0);"  />
				</td>
			<% End If %>
		</tr>
	<%
	End If
	
	If( CStr(Request("hidTenpoCd")) <> "0" Or CStr(Request("hidTenpoCd")) = "" )Then
		 '店舗設定
		for xIdx = 0 to ubound(apstrTimeInputCtrlTbl,2)

			xCol_BtnNmView = ""
			xCol_CountView = ""

			'--- 従業員選択
			select case apstrTimeInputCtrlTbl(CON_STAFF,xIdx)
			case "0"
				xStaff = "入力"
			case "1"
				xStaff = "一覧"
			case else
				xStaff = ""
			end select
		
			'--- 個人認証方式
			select case apstrTimeInputCtrlTbl(CON_STAFFNINSYO,xIdx)
			case "0"
				xStaffNinsyo = "なし"
			case "1"
				xStaffNinsyo = "パスワード"
			case "2"
				xStaffNinsyo = "静紋"
			case "3"
				xStaffNinsyo = "静紋（常時）"
			case else
				xStaffNinsyo = ""
			end select

			'--- 入店ボタン名称
			if isnull(apstrTimeInputCtrlTbl(CON_IN_SHOP_BTN_NM,xIdx)) or apstrTimeInputCtrlTbl(CON_IN_SHOP_BTN_NM,xIdx) = "" then
				xInShopBtnNm = ""
			else	
				xInShopBtnNm = apstrTimeInputCtrlTbl(CON_IN_SHOP_BTN_NM,xIdx) & " ／ "
			end if

			'--- 入店ボタン表示
			select case apstrTimeInputCtrlTbl(CON_IN_SHOP_BTN_KBN,xIdx)
			case "0"
				xInShopBtnKbn = "非表示"
			case "1"
				xInShopBtnKbn = "表示"
			case else
				xInShopBtnKbn = ""
			end select		
			
			'--- 退店ボタン名称
			if isnull(apstrTimeInputCtrlTbl(CON_OUT_SHOP_BTN_NM,xIdx)) or apstrTimeInputCtrlTbl(CON_OUT_SHOP_BTN_NM,xIdx) = "" then
				xOutShopBtnNm = ""
			else	
				xOutShopBtnNm = apstrTimeInputCtrlTbl(CON_OUT_SHOP_BTN_NM,xIdx) & " ／ "
			end if

			'--- 退店ボタン表示
			select case apstrTimeInputCtrlTbl(CON_OUT_SHOP_BTN_KBN,xIdx)
			case "0"
				xOutShopBtnKbn = "非表示"
			case "1"
				xOutShopBtnKbn = "表示"
			case else
				xOutShopBtnKbn = ""
			end select

			'--- ボタン名称／表示
			if xInShopBtnNm = "" and xInShopBtnKbn = "" then
				xCol_BtnNmView = ""
			else
				xCol_BtnNmView = "入店：" & xInShopBtnNm & xInShopBtnKbn
			end if
			if not(xOutShopBtnNm = "" and xOutShopBtnKbn = "") then
				if xCol_BtnNmView = "" then
					xCol_BtnNmView = "退店：" & xOutShopBtnNm & xOutShopBtnKbn
				else
					xCol_BtnNmView = xCol_BtnNmView & "<br>退店：" & xOutShopBtnNm & xOutShopBtnKbn
				end if
			end if
		
			'■カウント表示名称の設定取得
			xFCOwnerKigyoCD = 0
			if Not(afGetCountNmData(apstrTimeInputCtrlTbl(CON_FCOwnerCD,xIdx),xFCOwnerKigyoCD)) then
				Redim apstrCountNmTbl(2,0)
				apstrCountNmTbl(0,0) = "(カウント１)"
				apstrCountNmTbl(1,0) = "(カウント２)"
				apstrCountNmTbl(2,0) = "(カウント３)"
			end if

			'--- カウント1表示
			select case apstrTimeInputCtrlTbl(CON_COUNT1_VIEW_KBN,xIdx)
			case "0"
				xCount1ViewKbn = apstrCountNmTbl(0,0) & "：非表示"
			case "1"
				xCount1ViewKbn = apstrCountNmTbl(0,0) & "：表示"
			case else
				xCount1ViewKbn = ""
			end select
		
			'--- カウント2表示
			select case apstrTimeInputCtrlTbl(CON_COUNT2_VIEW_KBN,xIdx)
			case "0"
				xCount2ViewKbn = apstrCountNmTbl(1,0) & "：非表示"
			case "1"
				xCount2ViewKbn = apstrCountNmTbl(1,0) & "：表示"
			case else
				xCount2ViewKbn = ""
			end select
		
			'--- カウント3表示
			select case apstrTimeInputCtrlTbl(CON_COUNT3_VIEW_KBN,xIdx)
			case "0"
				xCount3ViewKbn = apstrCountNmTbl(2,0) & "：非表示"
			case "1"
				xCount3ViewKbn = apstrCountNmTbl(2,0) & "：表示"
			case else
				xCount3ViewKbn = ""
			end select
			
			'-- カウント表示
			if xCount1ViewKbn <> "" then xCol_CountView = xCount1ViewKbn
			if xCount2ViewKbn <> "" then
				if xCol_CountView = "" then 
					xCol_CountView = xCount2ViewKbn
				else
					xCol_CountView = xCol_CountView & "<br>" & xCount2ViewKbn
				end if
			end if
			if xCount3ViewKbn <> "" then
				if xCol_CountView = "" then 
					xCol_CountView = xCount3ViewKbn
				else
					xCol_CountView = xCol_CountView & "<br>" & xCount3ViewKbn
				end if
			end if
		
			'--- WEB画面サイズ
			select case apstrTimeInputCtrlTbl(CON_WEBSCREENSIZE_KBN,xIdx)
			case "0"
				xWebScreenSizeKbn = "標準（1200×800）"
			case "1"
				xWebScreenSizeKbn = "800×600"
			case else
				xWebScreenSizeKbn = ""
			end select

			if xCol_CountView = "" then
				xheight = ""
			else
				xheight = "height:45px"
			end if
			'--- 静紋パスワード
			if( ISNULL(apstrTimeInputCtrlTbl(CON_JOMON_PASSWORD,xIdx)) = False AND apstrTimeInputCtrlTbl(CON_JOMON_PASSWORD,xIdx) <> "" )Then
				xJyomonPassword = CStr(apstrTimeInputCtrlTbl(CON_JOMON_PASSWORD,xIdx))
				xJyomonPasswordVisible = "Visible"
			else
				xJyomonPassword = ""
				xJyomonPasswordVisible = "hidden"
			end if

		%>
		<tr id="divTimeInputCtrlListRow_<%= xIdx +1 %>">
			<!--店舗CD-->
			<td class="cell_field cell_right" nowrap ><%= apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx) %>
			<!--店舗名-->
			<td class="cell_field" nowrap>
				<span class="forLinkText" onclick="asjOpenTimeCtrlSet('<%= agstrKigyoCd %>','<% = apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx) %>','<%= xIdx +1 %>','<%= xFCOwnerKigyoCD %>');"><%= cfSetSpace(apstrTimeInputCtrlTbl(CON_TENPONM,xIdx)) %></span>
			</td>
			<td class="cell_field cell_center" nowrap><%=xStaff%></td>
			<td class="cell_field cell_center" nowrap><%=xStaffNinsyo%></td>
			<td class="cell_field" nowrap style="<%= xheight %>"><%=xCol_BtnNmView%></td>
			<td class="cell_field" nowrap><%=xCol_CountView%></td>
			<td class="cell_field cell_center" nowrap><%=xWebScreenSizeKbn%></td>
			<% If( CStr(Session("ComType")) = CON_ASPIT )Then %>
				<td width="80px" class="cell_field cell_center" nowrap><span id="strPassword_<%= apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx) %>"><% = xJyomonPassword %></span></td>
				<td width="100px" class="cell_field cell_center" nowrap>			
				<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_<%= apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx) %>" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
							class="img_button" style="visibility:<% = xJyomonPasswordVisible %>;" onclick="asPassDel('<%=agstrKigyoCd%>','<%=apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx)%>');"  />
				</td>
			<% ElseIf( CStr(Session("ComType")) = CON_HONBU )Then %>
				<td class="cell_field cell_center" nowrap>			
				<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_<%= apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx) %>" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
							class="img_button" style="visibility:<% = xJyomonPasswordVisible %>;" onclick="asPassDel('<%=agstrKigyoCd%>','<%=apstrTimeInputCtrlTbl(CON_TENPOCD,xIdx)%>');"  />
				</td>
			<% End If %>
		</tr>
		<%
		next
		%>
	<% End If %>
	</table>
	</div>
	
	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_timeInputCtrl_list" style="position:absolute; top:300px; left:350px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>
		
	<% 'hidden項目 %>
	<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="<% = agstrKigyoCd %>">
	<input type="hidden" id="hidTenpoCd_inputCtrl" name="hidTenpoCd_inputCtrl" value="<%= CStr(Request("hidTenpoCd")) %>" />
	<input type="hidden" name="hidKensakuHoukou" id="hidKensakuHoukou"	value="<%= apintKensakuHoko %>">	<!--検索方向-->
	<input type="hidden" name="hidRcdNumber"	 id="hidRcdNumber"		value="<%= apintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->

</form>
<% '【POPUP】ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定部 %>
<div id="divConfigTimeInputCtrlSetArea" class="PopupWrapper divConfigTimeInputCtrlSetArea"></div>
<% '--- 更新後画面表示切替処理エリア %>
<div id="divConfigTimeInputCtrlAfterUpdateArea" class="nodisp"></div>
<form action="config_timeinputctrl_list.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidSelect" name="hidSelect" value="true" />
	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
	<input type="hidden" id="hidName" name="hidName" />
	<input type="hidden" id="hidKeyCd" name="hidKeyCd" />
</form>
<% '【POPUP】店舗検索部 %>
<div id="divSearchTenpoArea" class="PopupWrapper divSearchTenpoArea">
	<%	Call csSearchTenpo_makeHtml("TMF590-4",agstrKigyoCd) %>
</div>

<%
'DB切断
Call cfCloseDatabase
%>
