<!-- Rev 22.7.7 kesaku.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*			　　: Rev 12.11.9 新iOS対応（ﾊﾞｸﾞ修正） by 高木
'*              : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*              :             既存バグ修正:検索開く/閉じるボタン表示制御不具合修正
'*              : Rev 20.5.20  No.147 店舗ログイン時の売上入力画面で売上データ存在チェックが機能しない不具合(help-5518 ) by 川村
'************************************************************************

'■定数宣言
Const P_CON_BACK_URL = "../taf100/default.asp"
Const P_CON_PASTDATE = "1900/1/1"

'■変数宣言
Dim apstrDateN_F				'対象期間FROM
Dim apstrDateN_T				'対象期間TO
Dim apstrDateG_F				'対象期間月度FROM
Dim apstrDateG_T				'対象期間月度TO
Dim apstrDateP_F				'対象期間先月度FROM
Dim apstrDateP_T				'対象期間先月度TO
Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月

DIm apintNendoFlg				'年度フラグ
Dim apintGetudoFlg				'月度フラグ
Dim apstrNendo					'年度
Dim apstrGetudo					'月度

Dim apintKBN					'店舗区分
Dim apstrTenpoDataTbl()			'店舗保存配列
Dim apstrTenpoDataCnt			'店舗保存配列・件数
Dim apstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

Dim apintIdx

Dim apintJyoken		'--- 検索条件（2:店舗、3：売上日）
Dim apstrYear
Dim apstrMonth
Dim apstrDay
Dim apstrSelTenpo
Dim apstrViewFlg	'--- 明細表示ﾌﾗｸﾞ(0:表示、1:非表示)　検索条件が有効かの判断

'--- 入力リセット用
Dim apstrLoadJyoken		'--- 検索条件
Dim apstrLoadDate		'--- 売上日
Dim apstrLoadTenpo		'--- 選択店舗Index

'--- 画面遷移用
Dim apstrSeniMotURL		'--- 遷移元URL
Dim apintDispCount		'--- 画面遷移回数用
Dim apintCookieCount	'--- Cookie特定用
Dim apintKensakuOn		'--- 検索実行判定
Dim apintNextSearchExc	'--- 次画面検索実行ﾌﾗｸﾞ
Dim apintKensakuBtnOn	'--- 検索ボタンON

%>
<%
sub csMain_Kensaku()
'************************************************************************
'*  関数名　　: sub csMain_Kensaku() 
'*  機能概要　: 検索条件部の処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*			　: Rev 12.11.9 新iOS対応（ﾊﾞｸﾞ修正） by 高木
'************************************************************************
Dim xBackFlg    '--- 戻り遷移用
Dim xBackurl    '--- 戻り先URL
Dim xKensaku

    apintKensakuBtnOn = 0
	
	'■画面遷移用初期処理
	if request("hidBackflg") <> "" then		'--- 戻りフラグ取得
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	if request("hidKensakuOn") <> "" and xBackFlg = 0 then	'--- 検索実行フラグ取得
	    apintKensakuOn = request("hidKensakuOn")
	else
	    apintKensakuOn = 0
	end if

 	Call cfMoveCount(apintCookieCount, apintDispCount)
 	
    If request("hidDispCount") <> "" and apintKensakuOn	<> 1 Then
	'■画面遷移時引継ぎ情報セット
		
		'■cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apintCookieCount,apintDispCount,xKensaku)

		'■取得値を変数に設定
		if xBackFlg = 1 then
			apintJyoken		= xKensaku("rdoJyoken")				'--- 検索条件（戻るの時）
		else
			apintJyoken		= "3"								'--- 検索条件（固定:店舗）
		end if
		apstrSelTenpo		= xKensaku("MeisaiselTenpo")		'--- 選択店舗CD
		if apstrSelTenpo = "" then
			apstrSelTenpo = aplngTenpoCd						'--- 選択店舗データがない場合、ログオン店舗とする
		end if
		'--- 店舗CDからIndexを取得
		apstrSelTenpo		= cfGetLogonTenpoIndex(apintFcMode,aplngKigyoCd,apstrSelTenpo,apstrLogonUserId,false)
		if apstrSelTenpo = "" then
			apstrSelTenpo = 0
		end if		

		apstrYear			= cint(xKensaku("selFromYear"))		'--- 売上日(年)
		apstrMonth			= cint(xKensaku("selFromMonth"))	'--- 売上日(月)
		apstrDay			= cint(xKensaku("selFromDay"))		'--- 売上日(日)
		if apintJyoken = "3" then
			apstrMonth	= cint(xKensaku("selGastudoMonth"))		'--- 月度(月)
		end if
		apstrSeniMotURL		= xKensaku("hidSeniMot")			'--- 遷移元URL
		apintNextSearchExc	= xKensaku("nextSearchExecuteFlg")	'--- 次画面検索実行フラグ
				
		'--- 検索条件が有効かの判断
		apstrViewFlg = 0
		if not afChkKensaku() then
			apstrViewFlg = 1
		else
			apintShoriMode  = 1		'--- 処理モードを「検索実行」押下時に
		end if
	else
	
	    If request("hidKensakuOn") <> "" Then
            apintKensakuBtnOn = 1
	    End If 
	    
		'■店舗の妥当性ﾁｪｯｸ(閉店店舗ﾛｸﾞｲﾝ)
		if apintLogonTenpoKbn = 0 then
			Select Case cfJudgeHeitenTenpo(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, false), False)
				Case SQL_NG			'--- ｴﾗｰ
					apintErrCd = 99
					Exit Sub
				Case SQL_DATA_NONE	'--- 閉店店舗
					apintErrCd = 13
					Exit Sub
				Case SQL_SUCCESS	'--- 閉店店舗でない
			End Select	
		end if
		
	'■通常初期表示情報セット
		apintJyoken = Request.Form("rdoJyoken")
		apstrYear = Request("Taisyo_Year")
		if apstrYear <> "" then
			apstrYear = cint(Request("Taisyo_Year"))
		end if
		apstrMonth = Request("Taisyo_Month")
		if apstrMonth <> "" then
			apstrMonth = cint(Request("Taisyo_Month"))
		end if
		apstrDay = Request("Taisyo_Day")
		if apstrDay <> "" then
			apstrDay = cint(Request("Taisyo_Day"))
		end if
		apstrSelTenpo = Request("selTenpo")
	End If

	'■データなしの場合初期値設定
	if apstrYear = "" or apstrYear = 0 then
		apstrYear = Cint(DatePart("yyyy",apstrSysDate))
	end if
	if apstrMonth = "" or apstrMonth = 0 then
		if apintJyoken = "3" or apintLogonTenpoKbn = 0 then
			apstrMonth = Cint(right(apstrGetudo, 2))
		else
			apstrMonth = Cint(DatePart("m",apstrSysDate))
		end if
	end if
	if apstrDay = "" or apstrDay = 0 then
		apstrDay = Cint(DatePart("d",apstrSysDate))
	end if
	if apstrSelTenpo = "" then
		apstrSelTenpo = 0
	end if

	'■画面初期表示時の検索条件
	apstrLoadJyoken   = Request("hidLoadJyoken")	'--- 検索条件
	apstrLoadDate	  = Request("hidLoadDate")		'--- 売上日
	apstrLoadTenpo	  = Request("hidLoadTenpo")		'--- 選択店舗Index
	If Cstr(apstrLoadJyoken) = "" Then
		apstrLoadJyoken = apintJyoken
		if apintLogonTenpoKbn = "1" then
			if apintJyoken = "2" then 
				apstrLoadJyoken = "3"
			elseif apintJyoken = "3" then
				apstrLoadJyoken = "2"
			else
				apstrLoadJyoken = "3"
				apintJyoken = "2"		
			end if	
		else
			apstrLoadJyoken = "2"
		end if
	End If
	If Cstr(apstrLoadDate) = "" Then
		apstrLoadDate = right("0000" & apstrYear, 4) & "/" & right("00" & apstrMonth, 2) & "/" & right("00" & apstrDay, 2)
	End If
	If Cstr(apstrLoadTenpo) = "" Then
		apstrLoadTenpo   = apstrSelTenpo
	End If
			
	'■戻り遷移先URL設定
	call csSetBackURL(apintKensakuOn,xBackFlg,apstrSeniMotURL,P_CON_BACK_URL,apstrSeniMotURL)

	'■検索条件の店舗ﾃﾞｰﾀ取得
''	if (afGetTenpo=false) then
''		exit sub
''	end if
	apintKBN = apintLogonTenpoKbn
	
	'■検索部のJavaScript
	Call asCreate_KensakuJavascript()

End sub

function afChkKensaku()
'************************************************************************
'*  関数名　　	: function afChkKensaku() 
'*  機能概要　	: 検索条件が有効かの判断処理(日付・店舗)
'*  引数　　　	: 無し
'*  戻り値　　	: True/false
'*  備考　　　	:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*  		    : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*  		    :             過去未来日チェック部分の未来日チェックを廃止
'************************************************************************
Dim xSql
Dim xCnt
Dim xArrayTbl()
Dim xGetDate

	afChkKensaku = false
	
	'--- 店舗
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apstrSelTenpo)
	xSql = xSql & "       ) WK_選択店舗"

	Select Case cfMkArraySearchData(xSql, xCnt, xArrayTbl, false)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afChkKensaku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
			
	'--- 遷移元日付データ
	xGetDate = right("0000" & apstrYear, 4) & "/" & right("00" & apstrMonth, 2) & "/" & right("00" & apstrDay, 2)
	
	'--- 売上日
	if (xGetDate < P_CON_PASTDATE) then		                                '--- 過去ﾁｪｯｸ
		apintErrCd = 1
		exit function
	elseif Trim(CStr(Session("ComType"))) <> "1" Then
		'--- ﾕｰｻﾞﾛｸﾞｲﾝ時の日付範囲とﾁｪｯｸ
		if apstrYear < (cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT) or apstrYear > cint(left(apstrDateG_T,4) + URIAGE_YEARRANGE_INPUT) then
			apintErrCd = 1
			exit function
		end if
	end if
		
	afChkKensaku = true

end function

function afGetHiduke()
'************************************************************************
'*  関数名　　	: function afGetHiduke() 
'*  機能概要　	: 決算日取得
'*  引数　　　	: 無し
'*  戻り値　　	: True/false
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
	Dim xSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNendo	
	Dim apstrbefore
	
	afGetHiduke = false
	
	apstrbefore=dateadd("m",-1,apstrSysDate)
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aplngKigyoCd

	Select Case cfMkArraySearchData(xSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		apintErrCd = 99
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintErrCd = 21
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	apintNendoFlg = apstrData(2,0)
	apintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	apstrKessanM = right("00" & clng(apstrData(0,0)),2)
	apstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(apstrSysDate,"yyyy/mm/dd"),apstrKessanD,apintGetudoFlg,apstrGetudo)
	call csGetGetudo(format(apstrbefore,"yyyy/mm/dd"),apstrKessanD,apintGetudoFlg,apstrbefore)

	'年度を検索
	apstrNendo= cfGetNendo(apstrGetudo,apstrKessanM,apintNendoFlg)
	
	call csChangeNendo(apstrNendo,right("00" & apstrKessanM,2),right("00" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,apstrDateN_F,apstrDateN_T)

	call csGetGetudoDate(apstrGetudo,apstrKessanD,apintGetudoFlg,apstrDateG_F,apstrDateG_T)
	
	call csGetGetudoDate(apstrbefore,apstrKessanD,apintGetudoFlg,apstrDateP_F,apstrDateP_T)
	
	afGetHiduke = true

End function
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　	: function afGetTenpo() 
'*  機能概要　	: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　	: 無し
'*  戻り値　　	: true/false
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
Dim xSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aplngKigyoCd 
 
	Select Case cfGetSearchData(xSql,apintKBN,false)
	case SQL_NG
	'ｴﾗｰ
		apintErrCd = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintErrCd = 22
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>

<%
sub asKensakuHTML()
'************************************************************************
'*  関数名　　	: sub asKensakuHTML() 
'*  機能概要　	: HTML文作成
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*  		    : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*  		    :             売上日選択範囲を当年-1年から当年+1年に変更
'*  		    : Rev 20.5.20  No.147 店舗ログイン時の売上入力画面で売上データ存在チェックが機能しない不具合(help-5518 ) by 川村
'************************************************************************
dim apintIdx
dim xradJyoken
dim xJyoken
dim xChecked_Uri
dim xChecked_Ten
Dim xYearMin
Dim xYearMax

	xradJyoken = apintJyoken
	xradJyoken = csLoadCookie("RdoJyoken", "2")

	if apintKBN = "1" then
		if xradJyoken = "2" then 
			xJyoken = "3"
		elseif xradJyoken = "3" then
			xJyoken = "2"
		else
			xJyoken = "3"
			xradJyoken = "2"		
		end if	
	else
		xJyoken = "2"
	end if
%>		

<form action="default.asp" method="post" name="frmKensaku" onsubmit="return false" target="_self">
	<table align="left" class="tbl_radius">
<%	if apintKBN = "1" then	%>
	<tr>
		<td nowrap width="100px" class="common_search_cell_header">
		<font color="white">検索条件</font></td>
		<td nowrap width="330px" class="cell_field tbl_border">
			<label><input type="radio" name="rdoJyoken" value="2" onclick="afInnerHTML(3); afGetYoubi();" <%= cfCompareToChecked(xradJyoken, 2)%>>売上日</label>
			<label><input type="radio" name="rdoJyoken" value="3" onclick="afInnerHTML(2);" <%= cfCompareToChecked(xradJyoken, 3)%>>店舗</label>
		</td></tr>
<%	else	%>
		<input type="hidden" name="rdoJyoken" value="3">
<%	end if	%>		
    
    <tr>
		<td nowrap width="100px" class="common_search_cell_header"><font color="white">売上日</font></td>
		<td nowrap width="330px" class="cell_field" id="idTaisyo" >
		
		<%	If Trim(CStr(Session("ComType"))) = "1" Then%>	
				<input type="text" name="Taisyo_Year" id="idFromYear" class="txtNum4" maxlength="4" value="<%= apstrYear%>">		
		<%	else
		
				if xJyoken = 3 then	%>
					<select size="1" name="Taisyo_Year" id="idFromYear" class="selNum5" onchange="afGetYoubi();">
			<%	else	%>
					<select size="1" name="Taisyo_Year" id="idFromYear" class="selNum5">
			<%	end if	

				if xJyoken <> 1 then
					for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT to cint(left(apstrDateG_T,4) + URIAGE_YEARRANGE_INPUT)
						if apintIdx = apstrYear then	%>
							<option value="<%= apintIdx %>" selected><%= apintIdx%></option>
					<%	else	%>
							<option value="<%= apintIdx %>"><%= apintIdx%></option>
					<%	end if	
					next	
				end if	
			end if
			
			if xJyoken <> 1 then	%>
				</select>&nbsp;年
			<%	if xJyoken = 3 then	%>
					<select name="Taisyo_Month" id="idFromMonth" size="1" class="selNum3" onchange="afGetYoubi();">
			<%	else	%>
					<select name="Taisyo_Month" id="idFromMonth" size="1" class="selNum3">
			<%	end if	
				for apintIdx = 1 to 12
					if apintIdx = apstrMonth then	%>
						<option value="<% = right("00" & apintIdx,2) %>" selected><%= apintIdx%></option>
				<%	else	%>
						<option value="<% = right("00" & apintIdx,2) %>"><%= apintIdx%></option>
				<%	end if
				next
					
				if xJyoken = 3 then	%>
					</select>&nbsp;月
			<%	else	%>
					</select>&nbsp;月度
			<%	end if	

			end if	%>
			
		<%	if xJyoken = 3 then	%>
				<select name="Taisyo_Day" id="idFromDay" size="1" class="selNum3" onchange="afGetYoubi();">
			<%	for apintIdx = 1 to 31
					if apintIdx = apstrDay then	%>
						<option value="<% = right("00" & apintIdx,2) %>" selected><%= apintIdx%></option>
				<%	else	%>
						<option value="<% = right("00" & apintIdx,2) %>"><%= apintIdx%></option>
				<%	end if
				next	%>
				</select>&nbsp;日&nbsp;<font id="Youbi"></font>&nbsp;&nbsp;
				<!--■ｶﾚﾝﾀﾞｰ画像-->
				<%
				xYearMin = Clng(cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT)
				xYearMax = Clng(cint(left(apstrDateG_F,4)) + URIAGE_YEARRANGE_INPUT)
				%>
				<img id="idCalender1" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
				 onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= xYearMin %>','<%= xYearMax %>',10,100);">
				<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		<%	end if	%>
	
		</td>
	</tr>
	
<%	if apintKBN = "1" then	%>
		<tr id="idTenpo" style="display:none">
			<td nowrap class="cell_header_search TenpoSearchAreaOpener">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field" >
				<% '100%だと線が消える（環境による？）ため、99%のサイズを直接指定' %>
				<select id="idTenpoSelector" name="selTenpo" style="width:99%"></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apstrSelTenpo%>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
			</td></tr>
<%	else	%>
		<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
<%	end if	%>		
	
	<tr><td></td><td>
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asReset(<%=apstrLoadJyoken%>);" alt="入力リセット" style="margin-top:5px;" align="right">
	</td></tr>
</table>

	<input type="hidden" name="hidShoriMode" value="<% = apintShoriMode %>">
	<input type="hidden" name="hidKensakuDisp" value="<%=Trim(Cstr(Request("hidKensakuDisp")))%>">

	<input type="hidden" name="hidTenpoKbn" value="<%= apintKBN %>">

	<input type="hidden" name="hidSysYear"	value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
	<input type="hidden" name="hidSysDay"	value="<% = DatePart("d",now) %>">
	<input type="hidden" name="hidGatudo"	value="<% = right(apstrGetudo,2) %>">
	<input type="hidden" name="hidGatudoy"	value="<% = DatePart("yyyy",apstrGetudo)%>">
	<input type="hidden" name="hidGatudoPm" value="<% = right("00" & DatePart("m",apstrDateP_F),2)%>">
	<input type="hidden" name="hidGatudoPd" value="<% = right("00" & DatePart("d",apstrDateP_F),2)%>">		

	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">

<!-- 画面初期表示項目(ﾒﾆｭｰから遷移、別画面から遷移時） -->
	<input type="hidden" name="hidLoadJyoken"	value="<% = apstrLoadJyoken %>">
	<input type="hidden" name="hidLoadDate"		value="<% = apstrLoadDate %>">
	<input type="hidden" name="hidLoadYear"		value="<% = left(apstrLoadDate,4) %>">
	<input type="hidden" name="hidLoadMonth"	value="<% = mid(apstrLoadDate,6,2) %>">
	<input type="hidden" name="hidLoadDay"		value="<% = right(apstrLoadDate,2) %>">
	<input type="hidden" name="hidLoadTenpo"	value="<% = apstrLoadTenpo %>">

<%
'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml()
'画面遷移用hidden項目
Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,apintKensakuOn,P_CON_BACK_URL,apstrSeniMotURL,apintNextSearchExc)
%>
</form>

<%
End sub
%>

<%
sub asKensakuHTML_ForSmartPhone()
'************************************************************************
'*  関数名　　	: sub asKensakuHTML_ForSmartPhone() 
'*  機能概要　	: HTML文作成（スマートフォン向け）
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*  		   : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
dim apintIdx
dim xradJyoken
dim xJyoken
dim xChecked_Uri
dim xChecked_Ten
Dim xYearMin
Dim xYearMax

	xradJyoken = apintJyoken
	xradJyoken = csLoadCookie("RdoJyoken", "2")

	if apintKBN = "1" then
		if xradJyoken = "2" then 
			xJyoken = "3"
		elseif xradJyoken = "3" then
			xJyoken = "2"
		else
			xJyoken = "3"
			xradJyoken = "2"		
		end if	
	else
		xJyoken = "2"
	end if
%>

<form action="default.asp" method="post" name="frmKensaku" onsubmit="return false" target="_self">

<table width="100%">
<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%">
	<colgroup>
		<col width="21%">
		<col width="79%">
	</colgroup>
<%	if apintKBN = "1" then	%>
	<tr>
		<td nowrap class="common_search_cell_header">
		<font color="white">検索条件</font></td>
		<td nowrap class="cell_field">
			<input type="radio" name="rdoJyoken" value="2" onclick="afInnerHTML_ForSmartPhone(3); afGetYoubi();" <%= cfCompareToChecked(xradJyoken, 2)%>><label for>売上日　　</label>
			<input type="radio" name="rdoJyoken" value="3" onclick="afInnerHTML_ForSmartPhone(2);" <%= cfCompareToChecked(xradJyoken, 3)%>><label for>店舗</label>
		</td></tr>
<%	else	%>
		<input type="hidden" name="rdoJyoken" value="3">
<%	end if	%>		
    
    <tr>
		<td nowrap  class="common_search_cell_header"><font color="white">売上日</font></td>
		<td  class="cell_field" id="idTaisyo" >
		
		<%	If Trim(CStr(Session("ComType"))) = "1" Then%>	
				<input type="text" name="Taisyo_Year" id="idFromYear" class="txtNum4" maxlength="4" value="<%= apstrYear%>">		
		<%	else
		
				if xJyoken = 3 then	%>
					<select size="1" name="Taisyo_Year" id="idFromYear" class="selNum4" onchange="afGetYoubi();">
			<%	else	%>
					<select size="1" name="Taisyo_Year" id="idFromYear" class="selNum4">
			<%	end if	

				if xJyoken <> 1 then
					for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT to cint(left(apstrDateG_T,4) + URIAGE_YEARRANGE_INPUT)
						if apintIdx = apstrYear then	%>
							<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
					<%	else	%>
							<option value="<% = apintIdx %>"><%=apintIdx%></option>
					<%	end if	
					next	
				end if	
			end if
		
			if xJyoken <> 1 then	%>
				</select>&nbsp;年
			<%	if xJyoken = 3 then	%>
					<select name="Taisyo_Month" id="idFromMonth" size="1" class="selNum2" onchange="afGetYoubi();">
			<%	else	%>
					<select name="Taisyo_Month" id="idFromMonth" size="1" class="selNum2">
			<%	end if	
				for apintIdx = 1 to 12
					if apintIdx = apstrMonth then	%>
						<option value="<% = right("00" & apintIdx,2) %>" selected><%=apintIdx%></option>
				<%	else	%>
						<option value="<% = right("00" & apintIdx,2) %>"><%=apintIdx%></option>
				<%	end if
				next
					
				if xJyoken = 3 then	%>
					</select>&nbsp;月
			<%	else	%>
					</select>&nbsp;月度
			<%	end if	

			end if	%>
			
		<%	if xJyoken = 3 then	%>
				<select name="Taisyo_Day" id="idFromDay" size="1" class="selNum2" onchange="afGetYoubi();">
			<%	for apintIdx = 1 to 31
					if apintIdx = apstrDay then	%>
						<option value="<% = right("00" & apintIdx,2) %>" selected><%=apintIdx%></option>
				<%	else	%>
						<option value="<% = right("00" & apintIdx,2) %>"><%=apintIdx%></option>
				<%	end if
				next	%>
				</select>&nbsp;日&nbsp;<font id="Youbi"></font>　&nbsp;

				<!--■ｶﾚﾝﾀﾞｰ画像-->				
				<%
				xYearMin = Clng(cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT)
				xYearMax = Clng(cint(left(apstrDateG_F,4)) + URIAGE_YEARRANGE_INPUT)
				%>
				<img id="idCalender1" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
				 onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= xYearMin %>','<%= xYearMax %>',0,0);">
				<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		<%	end if	%>
	
		</td>
	</tr>
	
<%	if apintKBN = "1" then	%>
		<tr id="idTenpo" style="display:none">
			<td nowrap class="cell_header_search TenpoSearchAreaOpener">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="15px" height="15px">
			</td>
			<td class="cell_field tbl_border" >
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apstrSelTenpo%>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
			</td></tr>
<%	else	%>
		<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
<%	end if	%>		
	
</table>

</td></tr>
<tr><td>

<table align="right">
	<tr><td>
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asReset_ForSmartPhone(<%=xJyoken%>);" alt="入力リセット" style="margin-top:2%;" align="right">
	</td></tr>
</table>

</td></tr>
</table>

	<input type="hidden" name="hidShoriMode"   value="<% = apintShoriMode %>">
	<input type="hidden" name="hidKensakuDisp" value="<%=Trim(Cstr(Request("hidKensakuDisp")))%>">

	<input type="hidden" name="hidTenpoKbn" value="<% = apintKBN %>">

	<input type="hidden" name="hidSysYear"  value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
	<input type="hidden" name="hidSysDay"	value="<% = DatePart("d",now) %>">
	<input type="hidden" name="hidGatudo"	value="<% = right(apstrGetudo,2) %>">
	<input type="hidden" name="hidGatudoy"	value="<% = DatePart("yyyy",apstrGetudo)%>">
	<input type="hidden" name="hidGatudoPm" value="<% = right("00" & DatePart("m",apstrDateP_F),2)%>">
	<input type="hidden" name="hidGatudoPd" value="<% = right("00" & DatePart("d",apstrDateP_F),2)%>">		

	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">

<!-- 画面初期表示項目(ﾒﾆｭｰから遷移、別画面から遷移時） -->
	<input type="hidden" name="hidLoadJyoken"	value="<% = apstrLoadJyoken %>">
	<input type="hidden" name="hidLoadDate"		value="<% = apstrLoadDate %>">
	<input type="hidden" name="hidLoadYear"		value="<% = left(apstrLoadDate,4) %>">
	<input type="hidden" name="hidLoadMonth"	value="<% = mid(apstrLoadDate,6,2) %>">
	<input type="hidden" name="hidLoadDay"		value="<% = right(apstrLoadDate,2) %>">
	<input type="hidden" name="hidLoadTenpo"	value="<% = apstrLoadTenpo %>">

<%
'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml()
'画面遷移用hidden項目
Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,apintKensakuOn,P_CON_BACK_URL,apstrSeniMotURL,apintNextSearchExc)
%>
</form>

<%
End sub
%>