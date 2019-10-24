<!-- config_timeinputctrl_set_main.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名		: config_timeinputctrl_set_main.asp
'*	機能概要		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面表示
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ項目の追加 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************

Dim xTargetNm			'-- 企業/店舗名称
Dim xStaff				'-- 従業員表示区分
Dim xStaffNinsyo		'-- 個人認証方式ﾌﾗｸﾞ
Dim xInShopBtnNm		'-- 入店ﾎﾞﾀﾝ名称
Dim xOutShopBtnNm       '-- 退店ﾎﾞﾀﾝ名称
Dim xInShopBtnKbn       '-- 入店ﾎﾞﾀﾝ表示区分
Dim xOutShopBtnKbn      '-- 退店ﾎﾞﾀﾝ表示区分
Dim xCount1ViewKbn      '-- ｶｳﾝﾄ1表示区分
Dim xCount2ViewKbn      '-- ｶｳﾝﾄ2表示区分
Dim xCount3ViewKbn      '-- ｶｳﾝﾄ3表示区分
Dim xWebScreenSizeKbn   '-- WEB画面ｻｲｽﾞ区分
Dim xJyomonPassword			'-- 静紋ﾊﾟｽﾜｰﾄﾞ
Dim xJyomonPasswordVisible	'-- 静紋ﾊﾟｽﾜｰﾄﾞﾎﾞﾀﾝ表示/非表示

Dim xCount1Nm			'-- ｶｳﾝﾄ1表示名
Dim xCount2Nm			'-- ｶｳﾝﾄ2表示名
Dim xCount3Nm			'-- ｶｳﾝﾄ3表示名

Dim xCol_BtnNmView		'-- ボタン名称／表示（入店）
Dim xCol_CountView		'-- カウント表示


Dim xWidth
Dim xWidthBtnNmView			
Dim xStaffNinsyoDisabled

	call asInitialSetting
	
%>
  <form id="frmSubWin" name="frmSubWin">
  
    <div class="common_search_div_title">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;"><%= P_CON_SUBTITLE_TIME%></div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    </div>
    <br>
    <br>
	<div id="idTimeInputCtrlSet">
    <table width="<%= xWidth %>">

        <tr>
        	<td width="300px" class="sub_cell_header cell_center"><%= xTargetNm %></td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button">
			</td>
        </tr>
	</table>
	<br>
    <table class="tbl_radius tbl_shadow" width="<%= xWidth %>">

        <tr>
        	<td class="sub_cell_header">従業員選択</td>
        	<td class="sub_cell_field" colspan="2">
				<input type="radio" name="rdoStaffKbn" id="rdoStaffKbn_0" value="0" <% = cfCompareToChecked(xStaff, 0) %>>
				<label for="rdoStaffKbn_0">入力</label>
				<input type="radio" name="rdoStaffKbn" id="rdoStaffKbn_1" value="1" <% = cfCompareToChecked(xStaff, 1) %>>
				<label for="rdoStaffKbn_1">一覧</label>
        	</td>
		</tr>
        <tr>
        	<td class="sub_cell_header">個人認証方式</td>
        	<td class="sub_cell_field" colspan="2">
				<input type="radio" name="rdoNinsyoKbn" id="rdoNinsyoKbn_0" value="0" <% = cfCompareToChecked(xStaffNinsyo, 0) %>>
				<label for="rdoNinsyoKbn_0">なし</label>
				<input type="radio" name="rdoNinsyoKbn" id="rdoNinsyoKbn_1" value="1" <% = cfCompareToChecked(xStaffNinsyo, 1) %>>
				<label for="rdoNinsyoKbn_1">パスワード</label>
				<input type="radio" name="rdoNinsyoKbn" id="rdoNinsyoKbn_2" value="2" <% = cfCompareToChecked(xStaffNinsyo, 2) %>>
				<label for="rdoNinsyoKbn_2">静紋</label>
				<input type="radio" name="rdoNinsyoKbn" id="rdoNinsyoKbn_3" value="3" <% = cfCompareToChecked(xStaffNinsyo, 3) %>>
				<label for="rdoNinsyoKbn_3">静紋（常時）</label>
        	</td>
		</tr>
        <tr>
        	<td width="160px" class="sub_cell_header" rowspan="2">ボタン名称／表示</td>
        	<td width="100px" class="sub_cell_header">入店</td>
        	<td width="310px" class="sub_cell_field">
        		<input type="text" name="txtInShopBtnNm" id="txtInShopBtnNm" class="txt_left" style="width:<%= xWidthBtnNmView %>" maxlength="20" value="<%= xInShopBtnNm %>">
				<input type="radio" name="rdoInShopBtnKbn" id="rdoInShopBtnKbn_1" value="1" <% = cfCompareToChecked(xInShopBtnKbn, 1) %>>
				<label for="rdoInShopBtnKbn_1">表示</label>
				<input type="radio" name="rdoInShopBtnKbn" id="rdoInShopBtnKbn_0" value="0" <% = cfCompareToChecked(xInShopBtnKbn, 0) %>>
				<label for="rdoInShopBtnKbn_0">非表示</label>
        	</td>
		</tr>
        <tr>
        	<td class="sub_cell_header">退店</td>
        	<td class="sub_cell_field">
        		<input type="text" name="txtOutShopBtnNm" id="txtOutShopBtnNm" class="txt_left" style="width:<%= xWidthBtnNmView %>" maxlength="20" value="<%= xOutShopBtnNm %>">
				<input type="radio" name="rdoOutShopBtnKbn" id="rdoOutShopBtnKbn_1" value="1" <% = cfCompareToChecked(xOutShopBtnKbn, 1) %>>
				<label for="rdoOutShopBtnKbn_1">表示</label>
				<input type="radio" name="rdoOutShopBtnKbn" id="rdoOutShopBtnKbn_0" value="0" <% = cfCompareToChecked(xOutShopBtnKbn, 0) %>>
				<label for="rdoOutShopBtnKbn_0">非表示</label>
        	</td>
		</tr>
        <tr>
        	<td class="sub_cell_header" rowspan="3">カウント表示</td>
        	<td class="sub_cell_header"><%= xCount1Nm %></td>
        	<td class="sub_cell_field">
				<input type="radio" name="rdoCount1ViewKbn" id="rdoCount1ViewKbn_1" value="1" <% = cfCompareToChecked(xCount1ViewKbn, 1) %>>
				<label for="rdoCount1ViewKbn_1">表示</label>
				<input type="radio" name="rdoCount1ViewKbn" id="rdoCount1ViewKbn_0" value="0" <% = cfCompareToChecked(xCount1ViewKbn, 0) %>>
				<label for="rdoCount1ViewKbn_0">非表示</label>
        	</td>
		</tr>
        <tr>
        	<td class="sub_cell_header"><%= xCount2Nm %></td>
        	<td class="sub_cell_field">
				<input type="radio" name="rdoCount2ViewKbn" id="rdoCount2ViewKbn_1" value="1" <% = cfCompareToChecked(xCount2ViewKbn, 1) %>>
				<label for="rdoCount2ViewKbn_1">表示</label>
				<input type="radio" name="rdoCount2ViewKbn" id="rdoCount2ViewKbn_0" value="0" <% = cfCompareToChecked(xCount2ViewKbn, 0) %>>
				<label for="rdoCount2ViewKbn_0">非表示</label>
        	</td>
		</tr>
		<tr>
        	<td class="sub_cell_header"><%= xCount3Nm %></td>
        	<td class="sub_cell_field">
				<input type="radio" name="rdoCount3ViewKbn" id="rdoCount3ViewKbn_1" value="1" <% = cfCompareToChecked(xCount3ViewKbn, 1) %>>
				<label for="rdoCount3ViewKbn_1">表示</label>
				<input type="radio" name="rdoCount3ViewKbn" id="rdoCount3ViewKbn_0" value="0" <% = cfCompareToChecked(xCount3ViewKbn, 0) %>>
				<label for="rdoCount3ViewKbn_0">非表示</label>
        	</td>
		</tr>
        <tr>
        	<td class="sub_cell_header">WEB画面サイズ(解像度)</td>
        	<td class="sub_cell_field" colspan="2">
				<input type="radio" name="rdoWebScreenSizeKbn" id="rdoWebScreenSizeKbn_0" value="0" <% = cfCompareToChecked(xWebScreenSizeKbn, 0) %>>
				<label for="rdoWebScreenSizeKbn_0">標準（1200×800）</label>
				<input type="radio" name="rdoWebScreenSizeKbn" id="rdoWebScreenSizeKbn_1" value="1" <% = cfCompareToChecked(xWebScreenSizeKbn, 1) %>>
				<label for="rdoWebScreenSizeKbn_1">800×600</label>
        	</td>
		</tr>

    </table>
	<table width="<%= xWidth %>">
		<tr><td>
    		<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
    		<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
		</td></tr>
	</table>
	</div>
	<br>

	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_timeInputCtrl_set" style="position:absolute; top:100px; left:175px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>	

<%	'■共通隠し項目作成
	Call asMakeCommonHidden_timeInputCtrl() 
	'--- 個別項目
%>	
</form>

<%
Sub asInitialSetting()
'************************************************************************
'*  関数名　　		: Sub asInitialSetting() 
'*  機能概要　		: 初期値の設定
'*  引数　　　		: 無し
'*  戻り値　　		: 
'*  備考　　　		:
'*	更新履歴		: Rev 12.7.27 新規作成 by 高木
'************************************************************************

	'■値を変数にセット	
	'--- 名称（企業/店舗）
	xTargetNm	= apstrMstDataTime(CON_NAME,0)
	'--- 従業員表示区分
	if isnull(apstrMstDataTime(CON_STAFF,0)) then
		xStaff = 0
	else
		xStaff = apstrMstDataTime(CON_STAFF,0)
	end if
	'--- 個人認証方式ﾌﾗｸﾞ
	if isnull(apstrMstDataTime(CON_STAFFNINSYO,0)) then
		xStaffNinsyo = 0
	else
		xStaffNinsyo = apstrMstDataTime(CON_STAFFNINSYO,0)
	end if
	'--- 入店ﾎﾞﾀﾝ名称
	if isnull(apstrMstDataTime(CON_IN_SHOP_BTN_NM,0)) then
		xInShopBtnNm = ""
	else
		xInShopBtnNm = apstrMstDataTime(CON_IN_SHOP_BTN_NM,0)
	end if
	'--- 退店ﾎﾞﾀﾝ名称
	if isnull(apstrMstDataTime(CON_OUT_SHOP_BTN_NM,0)) then
		xOutShopBtnNm = ""
	else
		xOutShopBtnNm = apstrMstDataTime(CON_OUT_SHOP_BTN_NM,0)
	end if
	'--- 入店ﾎﾞﾀﾝ表示区分
	if isnull(apstrMstDataTime(CON_IN_SHOP_BTN_KBN,0)) then
		xInShopBtnKbn = 1
	else
		xInShopBtnKbn = apstrMstDataTime(CON_IN_SHOP_BTN_KBN,0)
	end if
	'--- 退店ﾎﾞﾀﾝ表示区分
	if isnull(apstrMstDataTime(CON_OUT_SHOP_BTN_KBN,0)) then
		xOutShopBtnKbn = 1
	else
		xOutShopBtnKbn = apstrMstDataTime(CON_OUT_SHOP_BTN_KBN,0)
	end if
	'--- ｶｳﾝﾄ1表示区分
	if isnull(apstrMstDataTime(CON_COUNT1_VIEW_KBN,0)) then
		xCount1ViewKbn = 1
	else
		xCount1ViewKbn = apstrMstDataTime(CON_COUNT1_VIEW_KBN,0)
	end if
	'--- ｶｳﾝﾄ2表示区分
	if isnull(apstrMstDataTime(CON_COUNT2_VIEW_KBN,0)) then
		xCount2ViewKbn = 1
	else
		xCount2ViewKbn = apstrMstDataTime(CON_COUNT2_VIEW_KBN,0)
	end if
	'--- ｶｳﾝﾄ3表示区分
	if isnull(apstrMstDataTime(CON_COUNT3_VIEW_KBN,0)) then
		xCount3ViewKbn = 1
	else
		xCount3ViewKbn = apstrMstDataTime(CON_COUNT3_VIEW_KBN,0)
	end if
	'--- WEB画面ｻｲｽﾞ区分
	if isnull(apstrMstDataTime(CON_WEBSCREENSIZE_KBN,0)) then
		xWebScreenSizeKbn = 0
	else
		xWebScreenSizeKbn = apstrMstDataTime(CON_WEBSCREENSIZE_KBN,0)
	end if
	'--- 静紋パスワード
	if( ISNULL(apstrMstDataTime(CON_JYOMON_PASS, 0)) = False AND apstrMstDataTime(CON_JYOMON_PASS, 0) <> "" )Then
		xJyomonPassword = CStr(apstrMstDataTime(CON_JYOMON_PASS, 0))
		xJyomonPasswordVisible = "Visible"
	else
		xJyomonPassword = ""
		xJyomonPasswordVisible = "hidden"
	end if
	
	if apintBaseMstCnt = 0 then
		xCount1Nm = "(カウント１)"
		xCount2Nm = "(カウント２)"
		xCount3Nm = "(カウント３)"
	else
		xCount1Nm = apstrBaseMst(0,0)
		xCount2Nm = apstrBaseMst(1,0)
		xCount3Nm = apstrBaseMst(2,0)
	end if
		
	xWidth			= "570PX"
	xWidthBtnNmView = "160px"

	'--- ﾃﾞｰﾀの有無
	if isnull(apstrMstDataTime(CON_STAFF,0)) then
		apintDataFlg = 0
	else
		apintDataFlg = 1
	end if

End Sub
%>

<%
Sub asMakeCommonHidden_timeInputCtrl()
'************************************************************************
'*  関数名　　		: Sub asMakeCommonHidden_inputCtrl() 
'*  機能概要　		: HTML文作成(価格設定/端数設定 登録画面共通隠し項目)
'*  引数　　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*					: Rev 14.10.10 静紋ﾊﾟｽﾜｰﾄﾞの追加 by 藤本
'************************************************************************
%>
	<input type="hidden" name="hidDataFlg"	id="hidDataFlg"		value="<% = apintDataFlg %>">
	<input type="hidden" name="hidKigyoCd"	id="hidKigyoCd"		value="<% = agstrKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"	id="hidTenpoCd"		value="<% = agstrTenpoCd %>">
	<input type="hidden" name="hidRowIndex" id="hidRowIndex"	value="<% = apintRowIndex %>">
	<input type="hidden" name="hidTargetNm" id="hidTargetNm"	value="<% = xTargetNm %>">

	<input type="hidden" name="hidCount1Nm" id="hidCount1Nm"	value="<% = xCount1Nm %>">
	<input type="hidden" name="hidCount2Nm" id="hidCount2Nm"	value="<% = xCount2Nm %>">
	<input type="hidden" name="hidCount3Nm" id="hidCount3Nm"	value="<% = xCount3Nm %>">
	
	<input type="hidden" name="hidJyomonPassword" id="hidJyomonPassword"	value="<% = xJyomonPassword %>">
	<input type="hidden" name="hidJyomonPasswordVisible" id="hidJyomonPasswordVisible"	value="<% = xJyomonPasswordVisible %>">

	<input type="hidden" name="hidFCOwnerKigyoCD" id="hidFCOwnerKigyoCD"	value="<% = apstrFCOwnerKigyoCD %>">

<%	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
    
End Sub
%>
