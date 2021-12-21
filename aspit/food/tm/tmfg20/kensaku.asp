<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kesaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.10.5 新規作成 by 高木
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

	'■変数宣言
	Dim apstrDefMonth			'初期値(システム日付)-xTemp日(月)
	Dim apstrKessanM			'決算月
	Dim apstrKessanD			'決算日
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim apstrKitenbi			'基点日	
	Dim apstrNendo              '年度(ｾﾚｸﾄﾎﾞｯｸｽ範囲指定用)


	'■検索条件
	'--- 共通変数
	Dim apintHyojiKensu			'--- 表示件数（5/10/15/20/25）
	Dim apintSetteiTani			'--- ①価格定単位（1:FC、2:FC+仕入先、3:店舗、4:店舗+仕入先）
								'--- ②端数設定単位（1:企業、2:FC）
	Dim apintDataViewFlg		'--- 価格/端数設定（1：全て、2：未設定、3：設定済）
	Dim apstrSelFCOwner			'--- FCｵｰﾅｰ選択
	Dim apstrSelTenpo			'--- 店舗選択
	Dim apstrSelShiire			'--- 仕入先選択
	Dim apstrSelDaiBunrui		'--- 大分類選択
	Dim apstrSyokuzaiCd_From	'--- 食材ｺｰﾄﾞFrom
	Dim apstrSyokuzaiCd_To		'--- 食材ｺｰﾄﾞTo
	Dim apstrSyokuzaiName		'--- 食材名称
	Dim apintChkDaibunrui		'--- 検索表示指定-大分類（0:ﾁｪｯｸなし、1:ﾁｪｯｸあり）
	Dim apintChkSyokuzai		'--- 検索表示指定-食材（0:ﾁｪｯｸなし、1:ﾁｪｯｸあり）
	Dim apintChkToriatukai      '--- 取扱終了（1:含む）


Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
	'--- HTML作成
	if apintDispMode = 0 then
		Call asMakeSearchHTML
	else
		Call asMakeSearch_HasuHTML
	end if
End Sub


Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xCnt		'件数
	Dim xData()		'決算ﾃﾞｰﾀ
    Dim xNendoFlg	'年度フラグ
    Dim xGetudo     '月度
    Dim xTemp
    Dim xCol
    Dim xTo
    Dim xstrSysDate
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aplngKigyoCd

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		apintErrorCd = 1
		exit function
	Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	apstrKessanD = right("00" & xData(1,0),2) '決算日
	apstrKessanM = right("00" & xData(0,0),2) '決算月
	xNendoFlg = cint(xData(2,0))			  '年度ﾌﾗｸﾞ
	apintGetudoFlg = cint(xData(3,0))		  '月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(xstrSysDate, apstrKessanD, apintGetudoFlg, apstrDefMonth)
	'年度を検索
	Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKitenbi,xTo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	afGetHiduke = True

End Function


Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
	
	'企業食材マスタから起動時は、引継ぎ食材と検索用Cookieから設定値を取得する
	If apintStartingMode = 1 Then
		apintHyojiKensu      = request("hidHyojiKensu")			'--- 表示件数
		apintSetteiTani      = request("hidKakakuSetteiTani")	'--- 価格設定単位
		apstrSyokuzaiCd_From = request("hidSyokuzaiCd")			'--- 食材ｺｰﾄﾞFrom
		apstrSyokuzaiCd_To   = apstrSyokuzaiCd_From				'--- 食材ｺｰﾄﾞTo
		apintDataViewFlg     = request("hidDataViewFlg")		'--- 価格設定
	End If
	
	'■設定値が空の場合、初期値を設定
	If apintHyojiKensu = ""			Then apintHyojiKensu = 10		End If '--- 表示件数
	If apintSetteiTani = ""			Then apintSetteiTani = 1		End If '--- 価格/端数設定単位
	If apstrSelFCOwner = ""			Then apstrSelFCOwner = 0		End If '--- FCｵｰﾅｰ
	If apstrSelTenpo = ""			Then apstrSelTenpo = 0			End If '--- 店舗
	If apstrSelShiire = ""			Then apstrSelShiire = 0			End If '--- 仕入先
	If apstrSelDaiBunrui = ""		Then apstrSelDaiBunrui = 0		End If '--- 大分類
	if apstrSyokuzaiCd_From	= ""	then apstrSyokuzaiCd_From = ""	end if '--- 食材ｺｰﾄﾞFrom
	if apstrSyokuzaiCd_To = ""		then apstrSyokuzaiCd_To = ""	end if '--- 食材ｺｰﾄﾞTo
	if apstrSyokuzaiName = ""		then apstrSyokuzaiName = ""		end if '--- 食材名称
	If apintChkDaibunrui = ""		Then apintChkDaibunrui = 0		End If '--- 検索表示指定-大分類
	If apintChkSyokuzai  = ""		Then apintChkSyokuzai  = 1		End If '--- 検索表示指定-食材
	If apintDataViewFlg = ""		Then apintDataViewFlg = 1		End If '--- 価格設定
	If apintChkToriatukai = ""		Then apintChkToriatukai = 0		End If '--- 取扱終了		
		 
End Sub


Sub asMakeSearchHTML()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTML() 
'*  機能概要    : HTML文作成（価格設定）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.10.5 新規作成 by 高木
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xIdx
	Dim xMultipleSize
	Dim xRowSpan

	xMultipleSize = 7
	xRowSpan = 6

	'検索条件を設定
	Call asSetSearchItem()
%>
<!--HTML本文開始-->
<br>
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
	<div id="divKensaku" class="divKensakuFrame divKensaku" style="width:820px; height:250px;">
		<!--検索条件ヘッダ-->
		<table class="tbl_radius tbl_shadow tbl_border" style="width:810px;">
		<colgroup>
			<col width="110px">
			<col width="250px">
			<col width="100px">
			<col >
		</colgroup>
		<tr>
			<td class="common_search_cell_header">表示件数</td>
			<td class="cell_field">
				<select id="selKensu" name="selKensu" class="selNum3">
				<%For xIdx = 5 To 25 Step 5%>
				<option value="<%= xIdx %>" <% If xIdx = Cint(apIntHyojiKensu) Then Response.Write "selected" %>><%= xIdx %></option>
				<%Next%>
				</select>&nbsp;件
			</td>
			<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgShiireSakiSearch" class="img_button" width="20px" height="20px"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Shiiresaki_InitValue" name="Select_Shiiresaki_InitValue" value="<%= apstrSelShiire %>">
				<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" name="Select_Shiiresaki_FlagNoSelect" value="1">
				<select id="idShiiresakiSelector" name="selShiireList" class="sel_100per" ><!--style="display:none;"--></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header" rowspan="3">価格設定単位</td>
			<td class="cell_field" rowspan="3">
				<input type="radio" value="1" name="rdoSettingMode" id="rdoSettingMode_1" onclick='asTaniChange(1)' <% If apintSetteiTani = 1 Then %> checked <% End If %>><label for="rdoSettingMode_1">FC　</label>
				<input type="radio" value="2" name="rdoSettingMode" id="rdoSettingMode_2" onclick='asTaniChange(1)' <% If apintSetteiTani = 2 Then %> checked <% End If %>><label for="rdoSettingMode_2">FC＋仕入先</label><br>
				<input type="radio" value="3" name="rdoSettingMode" id="rdoSettingMode_3" onclick='asTaniChange(2)' <% If apintSetteiTani = 3 Then %> checked <% End If %>><label for="rdoSettingMode_3">店舗</label>
				<input type="radio" value="4" name="rdoSettingMode" id="rdoSettingMode_4" onclick='asTaniChange(2)' <% If apintSetteiTani = 4 Then %> checked <% End If %>><label for="rdoSettingMode_4">店舗＋仕入先</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header_search DaiBunruiSearchAreaOpener">大分類
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgDaiBunruiSearch" class="img_button" width="20px" height="20px"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_DaiBunrui_InitValue" name="Select_DaiBunrui_InitValue" value="<%= apstrSelDaiBunrui %>">
				<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
				<select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per" ><!--style="display:none;"--></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">食材コード</td>
			<td class="cell_field">
				<input type="text" id="txtSyokuzaiCD_From" name="txtSyokuzaiCD_From" class="txtNum13" maxlength="13">
				　～　
				<input type="text" id="txtSyokuzaiCD_To" name="txtSyokuzaiCD_To" class="txtNum13" maxlength="13">
			</td>
		</tr>
		<!-- FCｵｰﾅｰ名 -->
		<tr id="areaFC" style="display:none">
			<td class="cell_header_search FCOwnerSecondSearchAreaOpener" rowspan="<%=xRowSpan%>">FCｵｰﾅｰ名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field" rowspan="<%=xRowSpan%>">
				<input type="hidden" id="idSelect_FCOwner_InitValue"	name="Select_FCOwner_InitValue"	   value="<%= apstrSelFCOwner %>">
				<input type="hidden" id="idSelect_FCOwner_FlagNoSelect" name="Select_FCOwner_FlagNoSelect" value="1">
				<select id="idFCOwnerSelector" name="selFCOwnerList" class="sel_100per" multiple size="<%=xMultipleSize%>" ></select>
			</td>
		</tr>
		<!-- 店舗名 -->
		<tr id="areaTenpo" style="display:none">
			<td class="cell_header_search TenpoSecondSearchAreaOpener" rowspan="<%=xRowSpan%>">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field" rowspan="<%=xRowSpan%>">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<select id="idTenpoSelector" name="selTenpoList" class="sel_100per" multiple size="<%=xMultipleSize%>"></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">食材名称</td>
			<td class="cell_field">
				＊<input type="text" id="txtSyokuzaiName" name="txtSyokuzaiName" style="width:80%" maxlength="50">＊
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">価格設定</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSettei" id="rdoSettei_1" <% If apintDataViewFlg = 1 Then %> checked <% End If %>><label for="rdoSettei_1">全て</label>
				<input type="radio" value="2" name="rdoSettei" id="rdoSettei_2" <% If apintDataViewFlg = 2 Then %> checked <% End If %>><label for="rdoSettei_2">未設定</label>
				<input type="radio" value="3" name="rdoSettei" id="rdoSettei_3" <% If apintDataViewFlg = 3 Then %> checked <% End If %>><label for="rdoSettei_3">設定済</label>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">検索表示指定</td>
			<td class="cell_field">
				<input type="checkbox" value="1" name="chkDaibunrui" id="chkDaibunrui" <% if apintChkDaibunrui = 1 then %> checked <% end if %>><label for="chkDaibunrui">大分類</label>
				<input type="checkbox" value="1" name="chkSyokuzai"  id="chkSyokuzai"  <% if apintChkSyokuzai = 1  then %> checked <% end if %>><label for="chkSyokuzai">食材</label>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">取扱終了</td>
			<td class="cell_field">
				<input type="checkbox" value="1" name="chkToriatukai" id="chkToriatukai" <% if apintChkToriatukai = 1 then %> checked <% end if %>><label for="chkToriatukai">含む</label>
			</td>
		</tr>
		</table>

		<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
		<br>
		<table width="810px">
		<tr>
			<td>
				<%If apintStartingMode = 1 Then%>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" onclick="frmKensaku.reset();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" onclick="frmKensaku.reset();asjLoadCookie(0);">
				<%End If%>
			</td>
		</tr>
		</table>
	</div>
	<%
	'共通隠し項目作成
	Call asMakeCommonHiddenHTML()
	%>
</form>
<%
End Sub


Sub asMakeSearch_HasuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearch_HasuHTML() 
'*  機能概要　: HTML文作成（端数設定）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
	Dim xIdx
	Dim xMultipleSize
	Dim xRowSpan

	xMultipleSize = 5

	'検索条件を設定
	Call asSetSearchItem()
%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
	<div id="divKensaku" class="divKensakuFrame divKensaku" style="width:520px; height:auto;">
		<!--検索条件ヘッダ-->
		<table class="tbl_radius tbl_shadow tbl_border" style="width:510px;">
		<colgroup>
			<col width="110px">
			<col >
		</colgroup>
		<tr>
			<td class="common_search_cell_header">表示件数</td>
			<td class="cell_field">
				<select id="selKensu" name="selKensu" class="selNum3">
				<%For xIdx = 5 To 25 Step 5%>
				<option value="<%= xIdx %>" <% If xIdx = Cint(apIntHyojiKensu) Then Response.Write "selected" %>><%= xIdx %></option>
				<%Next%>
				</select>&nbsp;件
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">端数設定単位</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSettingMode_Hasu" id="rdoHasuSettingMode_1" onclick='asTaniChange_Hasu(3)' <% If apintSetteiTani = 1 Then %> checked <% End If %>><label for="rdoHasuSettingMode_1">企業</label>
				<input type="radio" value="2" name="rdoSettingMode_Hasu" id="rdoHasuSettingMode_2" onclick='asTaniChange_Hasu(4)' <% If apintSetteiTani = 2 Then %> checked <% End If %>><label for="rdoHasuSettingMode_2">FC</label>
			</td>
		</tr>
		<!-- FCｵｰﾅｰ名 -->
		<tr id="areaFC_Hasu" style="display:none">
			<td class="cell_header_search FCOwnerSecondSearchAreaOpener" style="height:85px">FCｵｰﾅｰ名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_FCOwner_InitValue"	name="Select_FCOwner_InitValue"	   value="<%= apstrSelFCOwner %>">
				<input type="hidden" id="idSelect_FCOwner_FlagNoSelect" name="Select_FCOwner_FlagNoSelect" value="1">
				<select id="idFCOwnerSelector" name="selFCOwnerList" class="sel_100per" multiple size="<%=xMultipleSize%>" ><!--style="display:none;"--></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">端数設定</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSettei" id="rdoSettei_1" <% If apintDataViewFlg = 1 Then %> checked <% End If %>><label for="rdoSettei_1">全て</label>
				<input type="radio" value="2" name="rdoSettei" id="rdoSettei_2" <% If apintDataViewFlg = 2 Then %> checked <% End If %>><label for="rdoSettei_2">未設定</label>
				<input type="radio" value="3" name="rdoSettei" id="rdoSettei_3" <% If apintDataViewFlg = 3 Then %> checked <% End If %>><label for="rdoSettei_3">設定済</label>
			</td>
		</tr>
		</table>
		<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
		<br>
		<table width="510px">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" onclick="frmKensaku.reset();asjLoadCookie(1);">
			</td>
		</tr>
		</table>
	</div>
	<%
	'共通隠し項目作成
	Call asMakeCommonHiddenHTML()
	%>
</form>
<%
End Sub


Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: HTML文作成(価格設定/端数設定共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.7 新規作成 by 高木
'************************************************************************
	%>	
	<input type="hidden" name="hidDispMode"			value="<% = apintDispMode %>">	
	<input type="hidden" name="hidStartingMode"		value="<% = apintStartingMode %>">
	<input type="hidden" name="hidapstrKitenDay"	value="<% = apstrKitenbi %>">
	<input type="hidden" name="hidPageIndex"		value="0">
	
	<!-- Cookie保存用検索項目 -->
	<input type="hidden" name="hidHyojiKensu"		value="<%= apintHyojiKensu %>">
	<input type="hidden" name="hidSetteiTani"		value="<%= apintSetteiTani %>">
	<input type="hidden" name="hidSelFCOwner"		value="<%= apstrSelFCOwner %>">
	<input type="hidden" name="hidSelTenpo"			value="<%= apstrSelTenpo %>">
	<input type="hidden" name="hidChkDaiBunrui"		value="<%= apintChkDaibunrui %>">
	<input type="hidden" name="hidChkSyokuzai"		value="<%= apintChkSyokuzai %>">

	<!-- 検索条件hidden項目	-->
	<input type="hidden" name="hidSelShiire"		value="<%= apstrSelShiire %>">
	<input type="hidden" name="hidSelDaiBunrui"		value="<%= apstrSelDaiBunrui %>">
	<input type="hidden" name="hidSyokuzaiCd_From"	value="<%= apstrSyokuzaiCd_From %>">
	<input type="hidden" name="hidSyokuzaiCd_To"	value="<%= apstrSyokuzaiCd_To %>">
	<input type="hidden" name="hidSyokuzaiName"		value="<%= apstrSyokuzaiName %>">
	<input type="hidden" name="hidDataViewFlg"		value="<%= apintDataViewFlg %>">
	<input type="hidden" name="hidChkToriatukai"	value="<%= apintChkToriatukai %>">
	
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"	   name="Select_Common_FormId"		 value="idFrmKensaku">
	<input type="hidden" id="idSelect_Common_TenpoTankaFlg"name="Select_Common_TenpoTankaFlg"value="<%= apintTenpoTankaFlg %>">
	<%
	
	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub


Sub asEditError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError(xErrCd) 
'*  機能概要　: エラー画面を表示
'*  引数　　　: xErrCd ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************
	Dim xMsg

	Select Case xErrCd
		Case 1
			'「企業マスタより決算月・決算日を取得できませんでした」
			xMsg = MSG_INF009
		case 2
			'「店舗マスタに必要なデータが存在しませんでした」
			xMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		case 3
			'「出力可能な店舗が登録されていません」
			xMsg = MSG_INF005_1
		case else
			'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	end select
%>
<!-- ｴﾗｰHTMLﾒｯｾｰｼﾞ表示 -->
<table align="center" height="100px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
</table>
<% 
End Sub 
%>