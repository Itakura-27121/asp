<!-- Rev 11.7.13 kesaku.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************

'■定数宣言
Const P_CON_BACK_URL = "../taf840/default.asp"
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

''Dim apintKBN					'店舗区分
Dim apstrTenpoDataTbl()			'店舗保存配列
Dim apstrTenpoDataCnt			'店舗保存配列・件数
Dim apstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

Dim apintIdx

Dim apintShoriFlg	'--- 処理ﾌﾗｸﾞ（0:自画面処理時、1:画面遷移時）

'■検索条件
Dim apstrYear		'--- 売上日（年）
Dim apstrMonth		'--- 売上日（月）
Dim apstrDay		'--- 売上日（日）
Dim apintMst		'--- マスタ設定
Dim apintInputKbn	'--- 入力区分
Dim apstrSelTenpo	'--- 選択店舗Index
Dim apstrViewFlg	'--- 明細表示ﾌﾗｸﾞ(0:表示、1:非表示)　検索条件が有効かの判断

Dim apstrLoadDate		'--- 売上日
Dim apstrLoadMstSet		'--- ﾏｽﾀ設定
Dim apstrLoadTenpo		'--- 選択店舗Index
Dim apstrLoadInputKbn	'--- 入力区分

'■更新処理
Dim apstrSelTenpoCd	'--- 選択店舗CD
Dim apstrSelDate	'--- 選択売上日

'■画面遷移用
Dim apstrSeniMotURL		'--- 遷移元URL
Dim apintDispCount		'--- 画面遷移回数用
Dim apintCookieCount	'--- Cookie特定用
Dim apintKensakuOn		'--- 検索実行判定
Dim apintNextSearchExc	'--- 次画面検索実行ﾌﾗｸﾞ


%>
<%
sub asMain_Kensaku()
'************************************************************************
'*  関数名　　: sub asMain_Kensaku() 
'*  機能概要　: 検索条件部の処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim xBackFlg    '--- 戻り遷移用
Dim xBackurl    '--- 戻り先URL
Dim xKensaku
Dim xDate

	apintShoriFlg = 0	'--- 処理ﾌﾗｸﾞ(自画面処理)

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
		
		apintShoriFlg	= 1		'--- 処理ﾌﾗｸﾞ(画面遷移処理)

		'■cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apintCookieCount,apintDispCount,xKensaku)

		'■取得値を変数に設定
		apstrSelTenpoCd		= xKensaku("MeisaiselTenpo")		'--- 選択店舗CD
		'--- 店舗CDからIndexを取得
		apstrSelTenpo		= cfGetLogonTenpoIndex(apintFcMode,aplngKigyoCd,apstrSelTenpoCd,apstrLogonUserId,false)
		if apstrSelTenpo = "" then
			apstrSelTenpo	= 0
		end if		

		apstrYear			= cint(xKensaku("selFromYear"))		'--- 売上日(年)
		apstrMonth			= cint(xKensaku("selFromMonth"))	'--- 売上日(月)
		apstrDay			= cint(xKensaku("selFromDay"))		'--- 売上日(日)		
		apintMst			= cint(xKensaku("rdoMstSet"))		'--- マスタ設定
		apintInputKbn		= cint(xKensaku("rdoInputKbn"))		'--- 入力区分
		
		apstrSeniMotURL		= xKensaku("hidSeniMot")			'--- 遷移元URL
		apintNextSearchExc	= xKensaku("nextSearchExecuteFlg")	'--- 次画面検索実行フラグ
		
		'--- 検索条件が有効かの判断
		apstrViewFlg = 0
		if not afChkKensaku() then
			apstrViewFlg = 1
''			exit sub
		else
			apintShoriMode  = 1		'--- 処理モードを「検索実行」押下時に
		end if
		
	else
		'■店舗の妥当性ﾁｪｯｸ(閉店店舗ﾛｸﾞｲﾝ)
		if apintLogonTenpoKbn = 0 then
			Select Case cfJudgeHeitenTenpo(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, false), False)
				Case SQL_NG			'--- ｴﾗｰ
					apintErrCd = 99
					Exit Sub
				Case SQL_DATA_NONE	'--- 閉店店舗
					apintErrCd = 34
					Exit Sub
				Case SQL_SUCCESS	'--- 閉店店舗でない
			End Select	
		end if

	'■通常初期表示情報セット
		apstrYear = Request("selFromYear")
		if apstrYear <> "" then
			apstrYear = cint(Request("selFromYear"))
		end if
		apstrMonth = Request("selFromMonth")
		if apstrMonth <> "" then
			apstrMonth = cint(Request("selFromMonth"))
		end if
		apstrDay = Request("selFromDay")
		if apstrDay <> "" then
			apstrDay = cint(Request("selFromDay"))
		end if
		apintMst = Request("rdoMst")
		apstrSelTenpo = Request("selTenpo")
		apstrSelTenpoCd = Request("selTenpoCd")
		apintInputKbn = Request("rdoInputKbn")		
	End If

	'■データなしの場合初期値設定
	if apstrYear = "" or apstrYear = 0 then
		apstrYear = Cint(DatePart("yyyy",apstrSysDate))
	end if
	if apstrMonth = "" or apstrMonth = 0 then
		apstrMonth = Cint(DatePart("m",apstrSysDate))
	end if
	if apstrDay = "" or apstrDay = 0 then
		apstrDay = Cint(DatePart("d",apstrSysDate))
	end if
	if apintMst = "" or apintMst = 0 then
		apintMst = 1
	end if
	if apstrSelTenpo = "" then
		apstrSelTenpo = 0
	end if
	if apstrSelTenpoCd = "" then
		apstrSelTenpoCd = 0
	end if
	if apintInputKbn = "" or apintInputKbn = 0 then
		apintInputKbn = 1
	end if
		
	apstrSelDate = right("0000" & apstrYear, 4) & "/" & right("00" & apstrMonth, 2) & "/" & right("00" & apstrDay, 2)
	
	'■画面初期表示時の検索条件
	apstrLoadDate	  = Request("hidLoadDate")		'--- 売上日
	apstrLoadMstSet   = Request("hidLoadMstSet")	'--- ﾏｽﾀ設定
	apstrLoadTenpo	  = Request("hidLoadTenpo")		'--- 選択店舗Index
	apstrLoadInputKbn = Request("hidLoadInputKbn")	'--- 入力区分
	If Cstr(apstrLoadDate) = "" Then
		apstrLoadDate = apstrSelDate
	End If
	If Cstr(apstrLoadMstSet) = "" Then
		apstrLoadMstSet = apintMst
	End If
	If Cstr(apstrLoadTenpo) = "" Then
		apstrLoadTenpo   = apstrSelTenpo
	End If
	If Cstr(apstrLoadInputKbn) = "" Then
		apstrLoadInputKbn   = apintInputKbn
	End If

	'■戻り遷移先URL設定
	call csSetBackURL(apintKensakuOn,xBackFlg,apstrSeniMotURL,P_CON_BACK_URL,apstrSeniMotURL)
	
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
			apintErrCd = 13
			Exit Function
	End Select
			
	'--- 遷移元日付データ
	xGetDate = right("0000" & apstrYear, 4) & "/" & right("00" & apstrMonth, 2) & "/" & right("00" & apstrDay, 2)
	
	'--- 売上日
	if (xGetDate < P_CON_PASTDATE) or (xGetDate > apstrSysDate) then		'--- 過去・未来日ﾁｪｯｸ
		apintErrCd = 11
		exit function
	elseif Trim(CStr(Session("ComType"))) <> "1" Then
		'--- ﾕｰｻﾞﾛｸﾞｲﾝ時の日付範囲とﾁｪｯｸ
		if apstrYear < (cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT) or apstrYear > cint(left(apstrDateG_T,4)) then
			apintErrCd = 11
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
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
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
		apintErrCd = 31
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
sub asKensakuHTML()
'************************************************************************
'*  関数名　　	: sub asKensakuHTML() 
'*  機能概要　	: HTML文作成
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************
dim apintIdx
Dim xYearMin
Dim xYearMax

%>		

<form action="default.asp" method="post" name="frmKensaku" onsubmit="return false" target="_self">
	<table align="left" class="tbl_radius">
    
    <tr>
		<td nowrap width="100px" class="common_search_cell_header"><font color="white">売上日</font></td>
		<td width="390px" class="cell_field" id="idTaisyo" nowrap>
		
	<%	If Trim(CStr(Session("ComType"))) = "1" Then
	%>		<input type="text" name="selFromYear" id="idFromYear" class="txtNum5" maxlength="4" value="<%= apstrYear%>"
			 onchange="">		
	<%	else
	%>		<select size="1" name="selFromYear" id="idFromYear" class="selNum5" onchange="afGetYoubi();">
			
	<%		for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT to cint(left(apstrDateG_T,4))
				if apintIdx = apstrYear then
	%>				<option value="<%= apintIdx %>" selected><%= apintIdx%></option>
	<%			else
	%>				<option value="<%= apintIdx %>"><%= apintIdx%></option>
	<%			end if	
			next	
		end if
	%>		</select>&nbsp;年&nbsp;
			
			<select name="selFromMonth" id="idFromMonth" size="1" class="selNum3" onchange="afGetYoubi();">
	<%	for apintIdx = 1 to 12
			if apintIdx = apstrMonth then
	%>			<option value="<% = right("00" & apintIdx,2) %>" selected><%= apintIdx%></option>
	<%		else
	%>			<option value="<% = right("00" & apintIdx,2) %>"><%= apintIdx%></option>
	<%		end if
		next
	%>		</select>&nbsp;月&nbsp;

			<select name="selFromDay" id="idFromDay" size="1" class="selNum3" onchange="afGetYoubi();">
	<%	for apintIdx = 1 to 31
			if apintIdx = apstrDay then
	%>			<option value="<% = right("00" & apintIdx,2) %>" selected><%= apintIdx%></option>
	<%		else
	%>			<option value="<% = right("00" & apintIdx,2) %>"><%= apintIdx%></option>
	<%		end if
		next
	%>		</select>&nbsp;日&nbsp;<font id="Youbi"></font>&nbsp;&nbsp;

	<%		'--- ｶﾚﾝﾀﾞｰ画像
			xYearMin = Clng(cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT)
			xYearMax = Clng(cint(left(apstrDateG_F,4)))
	%>
			<img id="idCalender1" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			 onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= xYearMin %>','<%= xYearMax %>',10,100);">
			<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	
		</td>
	</tr>
	
	<tr>
		<td nowrap width="100px" class="common_search_cell_header">
		<font color="white">マスタ設定</font></td>
		<td nowrap width="350px" class="cell_field tbl_border">
			<label><input type="radio" name="rdoMst" value="1" <%= cfCompareToChecked(apintMst, 1)%>>あり</label>
			<label><input type="radio" name="rdoMst" value="2" <%= cfCompareToChecked(apintMst, 2)%>>全て</label>
		</td></tr>
	
<%	if apintLogonTenpoKbn = "1" then
%>		<tr id="idTenpo">
			<td nowrap class="cell_header_search TenpoSearchAreaOpener"><font color="white">店舗名</font>
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
		<td nowrap width="350px" class="cell_field tbl_border">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apstrSelTenpo%>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
			</td></tr>
<%	else
%>		<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
<%	end if
%>		
	<tr>
		<td nowrap width="100px" class="common_search_cell_header">
		<font color="white">入力区分</font></td>
		<td nowrap width="350px" class="cell_field tbl_border">
			<label><input type="radio" name="rdoInputKbn" value="1" <%= cfCompareToChecked(apintInputKbn, 1)%>>値割引明細</label>
			<label><input type="radio" name="rdoInputKbn" value="2" <%= cfCompareToChecked(apintInputKbn, 2)%>>支払内訳</label>
		</td></tr>
	
	<tr><td></td><td>
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asReset();" alt="入力リセット" style="margin-top:5px;" align="right">
	</td></tr>
</table>

	<input type="hidden" name="hidShoriMode"   value="<%= apintShoriMode %>">
	<input type="hidden" name="hidKensakuDisp" value="<%=Trim(Cstr(Request("hidKensakuDisp")))%>">

	<input type="hidden" name="hidTenpoKbn"	   value="<%= apintLogonTenpoKbn %>">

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
	<input type="hidden" name="hidLoadDate"		value="<% = apstrLoadDate %>">
	<input type="hidden" name="hidLoadYear"		value="<% = left(apstrLoadDate,4) %>">
	<input type="hidden" name="hidLoadMonth"	value="<% = mid(apstrLoadDate,6,2) %>">
	<input type="hidden" name="hidLoadDay"		value="<% = right(apstrLoadDate,2) %>">
	<input type="hidden" name="hidLoadMstSet"	value="<% = apstrLoadMstSet %>">
	<input type="hidden" name="hidLoadTenpo"	value="<% = apstrLoadTenpo %>">
	<input type="hidden" name="hidLoadInputKbn"	value="<% = apstrLoadInputKbn %>">
	
<%
'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml()
'画面遷移用hidden項目
Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,apintKensakuOn,P_CON_BACK_URL,apstrSeniMotURL,apintNextSearchExc)
%>
</form>
</body>

<%
End sub
%>
