<!-- kensaku -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: kensaku.asp
'*	機能概要		: 環境設定画面
'*	備考			: 
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 19.9.6  No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************


Function afGetTemplateList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTemplateList
'*	機能概要		: 帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄマスタデータ取得処理
'*	引数			: ByRef rListTbl：帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄマスタデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xListCnt
	
	afGetTemplateList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾃﾝﾌﾟﾚｰﾄID]"
	xStr = xStr & ",[ﾃﾝﾌﾟﾚｰﾄ名称]"
	xStr = xStr & ",[帳票種別]"
	xStr = xStr & " FROM [MNT_帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ]"
	xStr = xStr & " WHERE [ﾌｧｲﾙ区分]=0"
	xStr = xStr & "  AND ([企業区分]=0 OR [企業区分]=" & Session("wk_ComType") & ")"
	xStr = xStr & "  AND ([企業CD]=0 OR [企業CD]=" & Session("Wk_ComCd") & ")"
	xStr = xStr & " ORDER BY [企業CD] DESC, [ﾃﾝﾌﾟﾚｰﾄID]"
	asOutputDebugModeSqlLogTxt("afGetTemplateList(kensaku.asp)")
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTemplateList(kensaku.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'帳票ファイルテンプレートマスタに必要なデータが存在しませんでした
		apstrMessage = Replace(MSG_INF006,"{0}","帳票ファイルテンプレートマスタ")
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTemplateList = True
	
End Function

Function afGetDefaultDate(ByVal vSysDate, ByRef rDefaultDate)
'************************************************************************
'*	関数名			: Function afGetDefaultDate
'*	機能概要		: カレンダー初期選択日付取得を取得
'*	引数			: ByVal vSysDate：システム日付(OUT)
'*					: ByRef rDefaultDate：カレンダー初期選択日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afGetDefaultDate = False
	
	rDefaultDate = vSysDate
	
	'SQL文
	xStr = "SELECT"
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		xStr = xStr & " 店舗売上初期日付"
	Else
		xStr = xStr & " 売上初期日付"
	End If
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & CStr(SESSION("WK_ComCD"))
	asOutputDebugModeSqlLogTxt("afGetDefaultDate(kensaku.asp)")
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetDefaultDate(kensaku.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case Else
		'SQL_SUCCESS
		If Not(IsNull(xValue)) Then
			If CInt(xValue) = 1 Then
				rDefaultDate = DateAdd("d", -1, vSysDate)
			End If
		End If
	End Select
	
	afGetDefaultDate = True
	
End Function

Function afGetGetsudoStartDate(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	機能概要		: 月度開始日を取得
'*	引数			: ByRef rValue：月度開始日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xEndDay
	
	afGetGetsudoStartDate = False
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & aplngLogonKigyoCd
	asOutputDebugModeSqlLogTxt("afGetGetsudoStartDate(kensaku.asp)")
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetGetsudoStartDate(kensaku.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'企業マスタより決算月・決算日を取得できませんでした
		apstrMessage = MSG_INF009
		Exit Function
	Case Else
		'SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), rValue, xEndDay)
	End Select
	
	afGetGetsudoStartDate = True
	
End Function

Sub asMake_Html()
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	機能概要		: 営業日報用検索画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 19.9.6  No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
Dim xBackFlg		'戻り判定ﾌﾗｸﾞ
Dim xCookieCount	'Cookie特定用
Dim xDispCount		'画面遷移回数用
Dim xKensaku		'検索条件取得用(配列)
Dim xBackURL		'自画面URL
Dim xCookieBackURL	'遷移元URL(cookie値)
Dim xSeniMotoURL	'画面遷移元URL
Dim xKensakuFlg		'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)
Dim xDefaultYear
Dim xDefaultMonth
Dim xDefaultDay
Dim xSelKigyo
Dim xTenpoCd
	If Request("hidBackflg") <> "" Then
		xBackFlg = Request("hidBackflg")
	Else
		xBackFlg = 0
	End If
	xBackURL = "../" & SESSION("PROCID") & "/default.asp"
	Call cfMoveCount(xCookieCount, xDispCount)
	If Request("hidDispCount") = "" Then
		xCookieBackURL = ""
		xDefaultYear = CInt(Left(apstrDefaultDate,4))
		xDefaultMonth = CInt(Mid(apstrDefaultDate,6,2))
		xDefaultDay = CInt(Right(apstrDefaultDate,2))
	Else
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,xCookieCount,xDispCount,xKensaku)
		xDefaultYear = xKensaku("selFromYear")
		xDefaultMonth = xKensaku("selFromMonth")
		xDefaultDay = xKensaku("selFromDay")
		xSelKigyo = xKensaku("KigyoCd")
		xTenpoCd = xKensaku("TenpoCd")
		xCookieBackURL = xKensaku("hidSeniMot")
		xKensakuFlg = xKensaku("nextSearchExecuteFlg")
	End If
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xCookieBackURL,xBackURL,xSeniMotoURL)
	If xSelKigyo = "" Then
		xSelKigyo = "0"
	End If

Const CON_HEAD_WIDTH = "90px"
Const CON_BODY_WIDTH = "320px"
%>
<div id="divKensaku" class="divKensakuFrame clearfix" style="width:450px;">
	<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table class="tbl_radius tbl_shadow tbl_border" id="tblKensaku">
	<colgroup>
		<col width="<% = CON_HEAD_WIDTH %>" />
		<col width="<% = CON_BODY_WIDTH %>" />
	</colgroup>
	<tr>
		<td class="common_search_cell_header" nowrap>対象日</td>
		<td class="cell_field" nowrap>
			<%
		        '対象日セレクトボックス
				'	引数1  : 初期選択年(日)
				'	引数2  : 初期選択月(日)
				'	引数3  : 初期選択日(日)
				'	引数4  : 選択可能最大年
				'	引数5  : 選択可能最小年
				'	引数6  : カレンダー表示位置(TOP)
				'	引数7  : カレンダー表示位置(LEFT)
				'	引数8  : カレンダー表示タイトル
				Call asDateHtml(xDefaultYear, xDefaultMonth, xDefaultDay, CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4))-URIAGE_YEARRANGE_PREV, 200, 100, "対象日")
			%>
		</td>
	</tr>
	<%	If SESSION("PROCID") = "TAR821" Then %>
	<tr>
		<td class="common_search_cell_header" nowrap>企業名(R)</td>
		<td class="cell_field" nowrap>
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per">
			</select>
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect"       name="Select_Kigyo_FlagNoSelect"        value="1">
			<input type="hidden" id="idSelect_Kigyo_InitValue"          name="Select_Kigyo_InitValue"           value="<%=xSelKigyo%>">
            <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType"   value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
		</td>
	</tr>
	<%	End If %>
	<%	If SESSION("PROCID") = "TAR822" Then %>
	<tr>
		<td class="common_search_cell_header" nowrap>企業名(E)</td>
		<td class="cell_field" nowrap>
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per">
			</select>
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect"       name="Select_Kigyo_FlagNoSelect"        value="1">
			<input type="hidden" id="idSelect_Kigyo_InitValue"          name="Select_Kigyo_InitValue"           value="<%=xSelKigyo%>">
            <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType"   value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
		</td>
	</tr>
	<%	End If %>
	<%	If CStr(SESSION("wk_ComType")) <> CON_TENPO Then %>
	<tr>
		<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
			店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field" nowrap>
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="8" multiple>
			</select>
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect"       name="Select_Tenpo_FlagNoSelect"      value="1">
            <input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
		</td>
	</tr>
	<%	End If %>
	<tr>
		<td class="common_search_cell_header" nowrap>出力ﾃﾝﾌﾟﾚｰﾄ</td>
		<td class="cell_field" nowrap>
			<select id="selTemplate" name="selTemplate" class="sel_100per" onchange="asjOnChangeTemplate()">
				<%	Call csMakeList(apTemplateListTbl, 0, 1, null, False, apTemplateListCnt) %>
			</select>
		</td>
	</tr>
	</table>
	<br>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button"
	 onclick="asjReset();" />
	
		<%
		'画面遷移用hidden項目
		Call csMoveDisp_hiddenHtml(xDispCount,xCookieCount,"",xBackURL,xSeniMotoURL,xKensakuFlg) 
		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
		%>
		<input type="hidden" name="hidPhase">
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmMain">
		<input type="hidden" id="idSelect_Tenpo_InitValue"     name="hidselTenpo"                value="<%= xTenpoCd %>">
	</form>
</div>
<div id="divMeisaiBlock">
</div>
<div id="divDebugBlock">
</div>
<%
	'店舗検索用
	Call csCreateTenpoSearchHtml()
End Sub

Sub asDateHtml(xInitDayY, xInitDayM, xInitDayD, xMaxY, xMinY, xCalenderTop, xCalenderLeft, xCalenderTitle)
'************************************************************************
'*  関数名		: Sub asDateHtml()
'*  機能概要	: 日付選択(To)のHTMLを生成
'*  引数		: xInitDayY      : 初期選択年(日)
'*				: xInitDayM      : 初期選択月(日)
'*				: xInitDayD      : 初期選択日(日)
'*				: xMaxY          : 選択可能最大年
'*				: xMinY          : 選択可能最小年
'*				: xCalenderTop   : カレンダーTOP位置
'*				: xCalenderLeft  : カレンダーLEFT位置
'*				: xCalenderTitle : カレンダータイトル
'*  備考		:
'*  更新履歴　: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
<!--
var apintTar820_InitDayY     = '<%= xInitDayY %>';
var apintTar820_InitDayM     = '<%= Right("0" & xInitDayM, 2)%>';
var apintTar820_InitDayD     = '<%= Right("0" & xInitDayD, 2)%>';
//-->
</script>
<span id="idTargetDateArea">
	<%'▽▽▽ 年 ▽▽▽ ※管理者ログイン時はテキスト入力%>
	<span id="idTargetDateArea_Year">
		<%If Trim(CStr(Session("ComType"))) = "1" Then%>
		<input type="text" id="idFromYear" name="selYear" class="txtNum4" maxlength="4" value="<% = xInitDayY %>" onchange="asjGetYoubi();">年
		<%Else%>
		<select id="idFromYear" name="selYear" onchange="asjGetYoubi();">
			<%For xIdx = xMinY To xMaxY%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
			<%Next%>
		</select>
		<label>年</label>
	</span>
	<%End If%>
	<%'▽▽▽ 月 ▽▽▽%>
	<span id="idTargetDateArea_Month">
		<select id="idFromMonth" name="selMonth" onchange="asjGetYoubi();">
			<%For xIdx = 1 To 12%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>
		<label>月</label>
	</span>
	<%'▽▽▽ 日 ▽▽▽%>
	<span id="idTargetDateArea_Day">
		<select id="idFromDay" name="selDay" onchange="asjGetYoubi();">
			<%For xIdx = 1 To 31%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>日
		<font id="idYoubi"></font>&nbsp;
		<%'カレンダー%>
		<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '<%= xCalenderTitle%>', '', asjGetYoubi, '<%=xMinY%>', '<%=xMaxY%>', <%= xCalenderTop%>, <%= xCalenderLeft%>);">
		<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
</span>
<%
End Sub

Sub asMakeTargetList(ByVal apvalTblData(), _
				ByVal apintValIdx,ByVal apintDispIdx, _
				ByVal apstrSelValue,ByVal apbolNoSelect, _
				ByVal apintRecCnt)
'************************************************************************
'*  関数名　　: Sub asMakeTargetList()
'*  機能概要　: リストボックス作成関数
'*			　: csMakeListは空文字に対応できない為個別対応
'*  引数　　　: ByVal apvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal apintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal apintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal apstrSelValue		リストボックス初期選択行VALUE値
'*  　　　　　: ByVal apbolNoSelect		TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*  　　　　　: ByVal apintRecCnt		取得レコード件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
DIM xintIdx		'繰り返し処理用添え字
Dim xstrHTML	'HTML文格納変数
	
	'「選択無し」表示あり
	If apbolNoSelect Then
		if apstrSelValue="NOSELECT" then
			Response.Write "<option value='NOSELECT' selected>選択なし</option>"
		else
			Response.Write "<option value='NOSELECT'>選択なし</option>"
		end if
	End If
	
	If apintRecCnt = 0 Then
		Exit Sub
	End If
	
	xintIdx = 0
	
	Do until xintIdx > ubound(apvalTblData,2)
		
		xstrHTML = Chr(13) & "<option value=""" & apvalTblData(apintValIdx,xintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			xstrHTML = xstrHTML &  """>"
		ELSEIf Cstr(apstrSelValue) = Cstr(apvalTblData(apintValIdx,xintIdx)) Then
			xstrHTML = xstrHTML &  """ selected>"
		Else
			xstrHTML = xstrHTML &  """>"
		End If
		xstrHTML = xstrHTML & apvalTblData(apintDispIdx,xintIdx) & "</option>"
		Response.Write xstrHTML
		xintIdx = xintIdx + 1
	loop
	
End sub
%>
