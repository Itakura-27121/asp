<!-- crw_view.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名  : crw_view.asp
'*  機能概要    : 発注書一覧画面表示
'*  備考        : 
'*  更新履歴    : Rev 12.2.2 新規作成 by 高木
'*              : Rev 22.1.7   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

Sub asCreateHtml_Meisai
'************************************************************************
'*  関数名      : asCreateHtml_Meisai 
'*  機能概要    : 明細HTML生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.2.2 新規作成 by 高木
'*              : Rev 22.1.7   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
'■定数宣言
Const CON_SHIIRESAKI_CD			= "0"
Const CON_SHIIRESAKI_NM			= "1"
Const CON_KIGYO_CD				= "2"
Const CON_KIGYO_NM				= "3"
Const CON_TENPO_CD				= "4"
Const CON_TENPO_NM				= "5"
Const CON_BUMON_CD				= "6"
Const CON_BUMON_NM				= "7"
Const CON_NOUHINBI				= "8"
Const CON_HAISOPTN_CD			= "9"
Const CON_HAISOPTN_NM			= "10"
Const CON_SELECT_FLG			= "11"
Const CON_HACCHU_CNT			= "12"
Const CON_HACCHU_KIN			= "13"
Const CON_COMMENT				= "14"
Const CON_HONBUHAISOBUMON_CD	= "15"

'■変数宣言
Dim xPage				'--- 現在ページ
Dim xPageMax			'--- 総ページ数
Dim xKensuInfomation	'--- 件数情報
Dim xVisibleBtnPrev		'--- 前のデータボタン表示スタイル
Dim xVisibleBtnNext		'--- 次のデータボタン表示スタイル

Dim xSubHeader			'--- ｻﾌﾞﾍｯﾀﾞｰ
Dim xShiiresakiCd		'--- 仕入先CD
Dim xHaisoPtnCd			'--- 配送ﾊﾟﾀｰﾝCD
Dim xHonbuHaisoBmnCd	'--- 本部配送部門CD
Dim xLinkItems			'--- ﾃﾞｰﾀ更新用項目格納変数(選択フラグ用)
Dim xLinkItems_comma	'--- ﾃﾞｰﾀ更新用項目格納変数(備考入力用 ｶﾝﾏ区切り)

Dim xIdx


	xShiiresakiCd		= ""
	xHaisoPtnCd			= ""
	
On Error Resume Next

	'■ページ制御部
	'--- 現在ページ
	xPage = clng(apintRcdNum) / clng(apintHyojiKensu) + 1
	'--- 総ページ数
	xPageMax = (clng(aplngMeisaiDataCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)
	'--- 件数情報
	xKensuInfomation = "件数：" & aplngMeisaiDataCnt & "件 "
	xKensuInfomation = xKensuInfomation & "（ <select id=""selPage"" name=""selPage"" class=""selNum2"">"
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
<form method="post" name="frmMeisai" id="frmMeisai" action="default_view.asp" onsubmit="return false" target="_self">
	
	<table width="800px">
		<%'--- PDF出力ﾎﾞﾀﾝ表示 %>
		<tr>
			<td width="100%" class="cell_left" colspan="5">
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
			</td>
		</tr>
		<%'--- その他ﾎﾞﾀﾝ表示 %>
		<tr>
			<td width="10.5%" class="cell_left">
				<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="idChkAllSelect" alt="全選択" class="img_button"/>
			</td>
			<td width="19.5%" class="cell_left">
				<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="idChkAllDeselect" alt="全選択解除" class="img_button"/>
			</td>
			<td width="13%" class="cell_left">
				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyDestPrev" alt="前のデータ" class="img_button"
				 style="visibility:<% = xVisibleBtnPrev %>;" />
			</td>
			<td width="*">
				<table width="100%">
				<tr>
					<td class="cell_header cell_center" nowrap><% = xKensuInfomation %></td>
				</tr>
				</table>
			</td>
			<td width="13%" class="cell_right">
				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyDestNext" alt="次のデータ" class="img_button"
				 style="visibility:<% = xVisibleBtnNext %>;" />
			</td>
		</tr>
	</table>
	<table id="tblMain" class="tbl_radius tbl_shadow tbl_border"  width="1100px">
		<tr>
			<td class="cell_header cell_center" width="40px">選択</td>
			<td class="cell_header cell_center" width="60px">納品日</td>
			<td class="cell_header cell_center" width="60px">店舗ｺｰﾄﾞ</td>
			<td class="cell_header cell_center" width="240px">店舗名</td>
			<td class="cell_header cell_center" width="60px">部門ｺｰﾄﾞ</td>
			<td class="cell_header cell_center" width="240px">部門名</td>
			<td class="cell_header cell_center" width="100px">発注数量</td>
			<td class="cell_header cell_center" width="100px">発注金額</td>
			<td class="cell_header cell_center" width="200px">備考</td>
		</tr>

		<%
		for xIdx = 0 to ubound(apstrMeisaiData,2)

			'--- 仕入先、配送ﾊﾟﾀｰﾝ、本部配送部門が異なる場合、ｻﾌﾞﾍｯﾀﾞｰ表示
			if Not(xShiiresakiCd = Cstr(apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx)) _
					and xHaisoPtnCd = Cstr(apstrMeisaiData(CON_HAISOPTN_CD,xIdx)) _
						and xHonbuHaisoBmnCd = Cstr(apstrMeisaiData(CON_HONBUHAISOBUMON_CD,xIdx)) _
						) then
				
				xSubHeader = ""
				xSubHeader = xSubHeader & cfIIf(apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx) = "0", _
												apstrMeisaiData(CON_HONBUHAISOBUMON_CD,xIdx), _
												apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx))
				xSubHeader = xSubHeader & " ： "
				xSubHeader = xSubHeader & apstrMeisaiData(CON_SHIIRESAKI_NM,xIdx)
				xSubHeader = xSubHeader & "　　配送パターン ： "
				xSubHeader = xSubHeader & apstrMeisaiData(CON_HAISOPTN_NM,xIdx)
				%>
				<tr>
					<td class="cell_field2 cell_left" nowrap colspan="9">
						<%= xSubHeader %>
					</td>
				</tr>
			<%
				'--- 比較用変数ｾｯﾄ
				xShiiresakiCd		= Cstr(apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx))
				xHaisoPtnCd			= Cstr(apstrMeisaiData(CON_HAISOPTN_CD,xIdx))
				xHonbuHaisoBmnCd	= Cstr(apstrMeisaiData(CON_HONBUHAISOBUMON_CD,xIdx))
			end if
			

			'--- 選択フラグ更新用
			xLinkItems = ""
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx)),8)				'--- 仕入先CD
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_KIGYO_CD,xIdx)),8)						'--- 企業CD
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_TENPO_CD,xIdx)),4)						'--- 店舗CD
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_BUMON_CD,xIdx)),4)						'--- 部門CD
			xLinkItems = xLinkItems & cfZeroFmt(clng(format(apstrMeisaiData(CON_NOUHINBI,xIdx),"yyyymmdd")),8)	'--- 納品日
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_HAISOPTN_CD,xIdx)),4)					'--- 配送ﾊﾟﾀｰﾝCD
			xLinkItems = xLinkItems & cfZeroFmt(clng(apstrMeisaiData(CON_HONBUHAISOBUMON_CD,xIdx)),8)			'--- 本部配送部門CD

			'--- 備考更新用
			xLinkItems_comma = ""
			xLinkItems_comma = xLinkItems_comma & apstrSessionID & ","							'--- SESSIONID
			xLinkItems_comma = xLinkItems_comma & apstrCreateDate & ","							'--- 作成日時
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_SHIIRESAKI_CD,xIdx) & ","	'--- 仕入先CD
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_KIGYO_CD,xIdx) & ","		'--- 企業CD
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_TENPO_CD,xIdx) & ","		'--- 店舗CD
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_BUMON_CD,xIdx) & ","		'--- 部門CD
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_NOUHINBI,xIdx) & ","		'--- 納品日
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_HAISOPTN_CD,xIdx) & ","	'--- 配送ﾊﾟﾀｰﾝCD
			xLinkItems_comma = xLinkItems_comma & apstrMeisaiData(CON_HONBUHAISOBUMON_CD,xIdx)	'--- 本部配送部門CD
			
			%>
			<tr>
				<%'--- 選択ﾌﾗｸﾞ %>
				<td class="cell_field cell_center" nowrap>
					<input type="checkbox" name="chkSelect" value="'<%= xLinkItems %>'" <%If Cint(apstrMeisaiData(CON_SELECT_FLG,xIdx)) = 1 Then Response.Write("checked") End If%>>
				</td>
				<%'--- 納品日 %>
				<td class="cell_field cell_center" nowrap><%= Right(apstrMeisaiData(CON_NOUHINBI,xIdx), 5) %></td>
				<%'--- 店舗ｺｰﾄﾞ %>
				<td class="cell_field cell_right" nowrap><%= apstrMeisaiData(CON_TENPO_CD,xIdx) %>
				</td>
				<%'--- 店舗名 %>
				<td class="cell_field cell_left" nowrap><%= apstrMeisaiData(CON_TENPO_NM,xIdx)  %></td>
				<%'--- 部門ｺｰﾄﾞ %>
				<td class="cell_field cell_right" nowrap><%= cfIIf(apstrMeisaiData(CON_BUMON_CD,xIdx)="0","",apstrMeisaiData(CON_BUMON_CD,xIdx)) %></td>
				<%'--- 部門名 %>
				<td class="cell_field cell_left" nowrap><%= apstrMeisaiData(CON_BUMON_NM,xIdx) %></td>
				<%'--- 発注件数 %>
				<td class="cell_field cell_right" nowrap><%= cfCommaEditing(apstrMeisaiData(CON_HACCHU_CNT,xIdx),1) %></td>
				<%'--- 発注金額 %>
				<td class="cell_field cell_right" nowrap><%= cfCommaEditing(apstrMeisaiData(CON_HACCHU_KIN,xIdx),1) %></td>
				<%'--- 備考 %>
				<td id="idComment_<%= xIdx %>" class="cell_field cell_left" nowrap>
				<%
				If apstrMeisaiData(CON_COMMENT,xIdx) <> "" then
				%>
					<span class="forLinkText" onclick="asjOpenCommentSet('<%= xLinkItems_comma %>','<%= xIdx %>','1','<%'= apstrMeisaiData(CON_COMMENT,xIdx) %>');">
						<%= left(apstrMeisaiData(CON_COMMENT,xIdx), 20) %>
					</span>
				<%
				else
				%>	
					<img src="<% = G_CON_IMG_ICON_COMMENT %>" alt="備考入力"
					 onclick="asjOpenCommentSet('<%= xLinkItems_comma %>','<%= xIdx %>','0','');" class="img_button" />
				<%
				end if
				%>
				</td>
			</tr>
		<%
		next
		%>
	</table>
			
	<% 'hidden項目 %>
	<input type="hidden" name="hidCreateDate_crw"	 id="hidCreateDate_crw"		value="<%= apstrCreateDate %>">	<!--検索方向-->
	<input type="hidden" name="hidKensakuHoukou_crw" id="hidKensakuHoukou_crw"	value="<%= apintKensakuHoko %>">	<!--検索方向-->
	<input type="hidden" name="hidRcdNumber_crw"	 id="hidRcdNumber_crw"		value="<%= apintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->

	<%'--- セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>

</form>
<% '【POPUP】備考入力画面表示エリア %>
<div id="idCommentSetArea" class="PopupWrapper divCommentSetArea"></div>
<% '--- 更新後処理エリア(備考入力、選択ﾁｪｯｸ) %>
<div id="idAfterUpdateArea"></div>

<%
end sub
%>