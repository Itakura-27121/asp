<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
%>

<%
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID

'日付変数
Dim apstrKessanD		'決算日
Dim apstrKessanM		'決算月
Dim apintNendoFlg		'年度ﾌﾗｸﾞ
Dim apstrNendo			'年度
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apstrGetudo			'月度
Dim apstrDefYear		'システム日付-xTemp日(年)
Dim apstrDefMonth		'システム日付-xTemp日(月)
Dim apstrDefDay			'システム日付-xTemp日(日)
Dim apstrSyu_Syonichi	'週初日
Dim apintSyu_Yobi		'週初曜日
Dim apstrKitenDate		'基点日

'画面遷移Cookie用変数
Dim apintCookieRdoSort       	'表示順
Dim apintCookieSelKigyo      	'企業CD
Dim apintCookieSelTenpo      	'店舗CD
Dim apintCookieRdoUriage     	'表示条件
Dim apintCookieRdoHyoji      	'対象期間
Dim apintCookieYear				'対象期間(年)
Dim apintCookieMonth			'対象期間(月)
Dim apintCookieDay				'対象期間(日)
Dim apintCookieSelWeekPerPage	'グラフ表示
Dim apintCookieRdoShuturyoku 	'出力内容
Dim apintCookieMeisaiKigyo		'明細企業CD
Dim apintCookieMeisaiTenpo		'明細店舗CD


'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL                '自画面URL
Dim apintKensakuFlg				'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)
%>


<%
Function afKensakuMain()
'************************************************************************
'*  関数名　　　: Function afKensakuMain()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************

	afKensakuMain = False

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")



	'日付取得
	If Not afGetHiduke() Then Exit Function

	'【！必須！】HTML表示前の処理の最初に以下関数を必ず呼び出してください
	'■店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, True) Then
		apintErrCd = 2
		Exit Function
	End If
	
	'【任意】企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 3
		Exit Function
	End If
	
	'【任意】店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 2
		Exit Function
	End If

	afKensakuMain = True

End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　　: Function afGetHiduke()
'*  機能概要　　: 決算日取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql				'SQL文字列
Dim xCnt				'件数
Dim xData()				'決算ﾃﾞｰﾀ
Dim xTemp
Dim xCol
Dim xSystemDate

	afGetHiduke = False

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xSystemDate = Left(cfSetDatetime(),10)

	xSql = ""
	xSql = xSql & " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,売上初期日付,店舗売上初期日付"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & "   LEFT JOIN M_企業修正"
	xSql = xSql & "     ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	apstrKessanD      = Right("00" & xData(1,0),2)	'決算日
	apstrKessanM      = Right("00" & xData(0,0),2)	'決算月
	apintNendoFlg     = xData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg    = xData(3,0)					'月度ﾌﾗｸﾞ
	apstrSyu_Syonichi = xData(4,0)					'週初日
	apintSyu_Yobi     = xData(5,0)					'週初曜日
	
	Call csGetGetudo(xSystemDate,apstrKessanD,apintGetudoFlg,apstrGetudo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(apstrGetudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		'本部ﾛｸﾞｲﾝ
		xCol = 6
	Else
		'店舗ﾛｸﾞｲﾝ
		xCol = 7
	End If
	
	If xData(xCol,0) = "" Or IsNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	
	apstrDefDay = Format(DateAdd("d",-1*cint(xTemp),xSystemDate),"yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
	
	Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKitenDate,xTemp)	'対象日取得

	afGetHiduke = True

End function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　　: Sub asSetSearchItem()
'*  機能概要　　: 検索条件設定(画面遷移時)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	If Request("hidBackflg") <> "" Then
	    xBackFlg = request("hidBackflg")
	Else
	    xBackFlg = 0
	End If
	
	'戻り先URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If Request("hidDispCount") <> "" Then
		'Cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")		  '遷移元URL設定

		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
		'検索条件
		apintCookieRdoSort        = xArr("rdoSortOrder190")	'表示順
		apintCookieSelKigyo       = xArr("KigyoCd")			'企業名
		apintCookieSelTenpo       = xArr("TenpoCd")			'店舗名
		apintCookieRdoUriage      = xArr("rdoUriage")		'表示条件
		apintCookieRdoHyoji       = xArr("rdoYearDayJyoken")'対象期間
		apintCookieYear           = xArr("selFromYear")		'対象期間(年)
		apintCookieMonth          = xArr("selFromMonth")	'対象期間(月)
		apintCookieDay            = xArr("selFromDay")		'対象期間(日)
		apintCookieSelWeekPerPage = xArr("selPage")			'グラフ表示
		apintCookieRdoShuturyoku  = xArr("rdoShuturyoku")	'出力内容
		'明細条件
		apintCookieMeisaiKigyo    = xArr("MeisaiselKigyo")	'明細企業CD
		apintCookieMeisaiTenpo    = xArr("MeisaiselTenpo")	'明細店舗CD
	End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)

	'初期設定
	If Cstr(apintCookieSelKigyo) = "" Then
		apintCookieSelKigyo = 0
	End If
	If Cstr(apintCookieSelTenpo) = "" Then
		apintCookieSelTenpo = 0
	End If

End Sub
%>

<%
Sub asMakeKensakuHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeKensakuHtml()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTable
Dim xTitle
Dim xField
Dim xField_2
Dim xKigyoTitle
Dim xTenpoRow
Dim xDateField

	'画面遷移Cookie変数を取得
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"
	Call asSetSearchItem()

	xTable   = "width:100%;"
	xTitle   = "width:80px;"
	xField   = "width:300px;"
	xField_2 = "width:auto;"

	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		xDateField = "height:40px;"
	End If

	xKigyoTitle = ""
	xTenpoRow   = 0
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			xTenpoRow = 5
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case Else
		'本部・店舗・SVR
			If Cstr(Session("wk_ComType")) <> CON_TENPO Then
			'店舗以外
				xTenpoRow = 6
			End If
	End Select

%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="<%=xTable%>">
    <tr>
	<%'表示順%>
		<td class="common_search_cell_header" style="<%=xTitle%>">表示順</td>
		<td class="cell_field" style="<%=xField%>">
			<input type="radio" name="rdoSort" id="rdoSort_1" value="1" checked><label for="rdoSort_1">週順</label>
			<input type="radio" name="rdoSort" id="rdoSort_2" value="2"><label for="rdoSort_2">金額順</label>
			<input type="radio" name="rdoSort" id="rdoSort_3" value="3"><label for="rdoSort_3">客数順</label>
	<%If Cstr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
	<%'企業名%>
			<input type="hidden" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
	<%Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
		</td>
		<td class='common_search_cell_header' style="<%=xTitle%>"><%=xKigyoTitle%></td>
		<td class='cell_field' style="<%=xField_2%>">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%= apintCookieSelKigyo %>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
	<%End If%>
		</td>
	<%If Cstr(xTenpoRow) = "6" Then'本部・SVRﾛｸﾞｲﾝ%>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" style="<%=xTitle%>" rowspan="<%= xTenpoRow %>">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="13" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	<%ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
	<%End If%>
	</tr>
	<tr>
	<%'表示条件%>
		<td class="common_search_cell_header" style="<%=xTitle%>">表示条件</td>
		<td class="cell_field">
			<input type="radio" name="rdoUriage" id="rdoUriage_1" value="1" checked><label for="rdoUriage_1">純売上(税込)</label>
			<input type="radio" name="rdoUriage" id="rdoUriage_2" value="2"><label for="rdoUriage_2">純売上(税抜)</label>
		<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
			<br>
		<%End If%>
			<input type="radio" name="rdoUriage" id="rdoUriage_3" value="3"><label for="rdoUriage_3">総売上(税込)</label>
			<input type="radio" name="rdoUriage" id="rdoUriage_4" value="4"><label for="rdoUriage_4">総売上(税抜)</label>
		</td>
	<%If Cstr(xTenpoRow) = "5" Then'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" rowspan="<%= xTenpoRow %>">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="11" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	<%End If%>
	</tr>
	<tr>
		<td class="common_search_cell_header" rowspan="2">対象期間</td>
	<%'対象期間(上段)  年度 or 日%>
		<td class="cell_field">
			<input type="radio" name="rdoHyoji" id="rdoHyoji_1" value="1" checked onclick="afInnerHtml();"><label for="rdoHyoji_1">年度指定</label>
			<input type="radio" name="rdoHyoji" id="rdoHyoji_2" value="2" onclick="afInnerHtml();"><label for="rdoHyoji_2">日付指定</label>
		</td>
	</tr>
	<tr>
	<%'対象期間(下段)  Select年度 or Select年月日%>
		<td class="cell_field" style="<%= xDateField %>">
			<span id="idHyojiKikan"></span>
		</td>
	</tr>
	<tr>
	<%'グラフ表示SelectBox%>
		<td class="common_search_cell_header">グラフ表示</td>
		<td class="cell_field">１頁&nbsp;
			<select name="selWeekPerPage" class="selNum2">
			<%For xIdx = 1 To 53%>
				<option value="<%=xIdx%>" <%If xIdx = 20 Then Response.Write("selected") End If%>><%=xIdx%></option>
			<%Next%>
			</select>行
		</td>
	</tr>
<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then
  '店舗ﾛｸﾞｲﾝ時は非表示　※値は「店舗明細で固定」%>
	<tr>
	<%'出力内容%>
		<td class="common_search_cell_header">出力内容</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0"><label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1"><label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" checked><label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
	</tr>
<%Else%>
			<input type="hidden" name="rdoShuturyoku" value="0">
<%End If%>
</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" onclick="document.frmKensaku.reset();afKensakuReset();" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<!-- 店舗ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDate%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

	<!-- 日付hidden項目 -->
	<input type="hidden" name="hidNendoFlg"     value="<% = apintNendoFlg %>">
	<input type="hidden" name="hidGetudoFlg"    value="<% = apintGetudoFlg %>">
	<input type="hidden" name="hidSyu_Syonichi" value="<% = apstrSyu_Syonichi %>">
	<input type="hidden" name="hidSyu_Yobi"     value="<% = apintSyu_Yobi %>">
	<input type="hidden" name="hidKessanM"      value="<% = apstrKessanM %>">
	<input type="hidden" name="hidKessanD"      value="<% = apstrKessanD %>">

	<!-- 画面遷移Cookie値 -->
	<input type="hidden" name="hidCookieRdoSort"        value="<%= apintCookieRdoSort %>">
	<input type="hidden" name="hidCookieSelKigyo"       value="<%= apintCookieSelKigyo %>">
	<input type="hidden" name="hidCookieSelTenpo"       value="<%= apintCookieSelTenpo %>">
	<input type="hidden" name="hidCookieRdoUriage"      value="<%= apintCookieRdoUriage %>">
	<input type="hidden" name="hidCookieRdoHyoji"       value="<%= apintCookieRdoHyoji %>">
	<input type="hidden" name="hidCookieYear"           value="<%= apintCookieYear %>">
	<input type="hidden" name="hidCookieMonth"          value="<%= apintCookieMonth %>">
	<input type="hidden" name="hidCookieDay"            value="<%= apintCookieDay %>">
	<input type="hidden" name="hidCookieSelWeekPerPage" value="<%= apintCookieSelWeekPerPage %>">
	<input type="hidden" name="hidCookieRdoShuturyoku"  value="<%= apintCookieRdoShuturyoku %>">
	<input type="hidden" name="hidCookieMeisaiKigyo"    value="<%= apintCookieMeisaiKigyo %>">
	<input type="hidden" name="hidCookieMeisaiTenpo"    value="<%= apintCookieMeisaiTenpo %>">
	<%If Cstr(apintCookieMeisaiKigyo) <> "" Then%>
		<input type="hidden" name="selMeisaiTenpo"      value="<%= cfZeroFmt(apintCookieMeisaiKigyo,8) & cfZeroFmt(apintCookieMeisaiTenpo,5) %>">
	<%Else%>
		<input type="hidden" name="selMeisaiTenpo"      value="">
	<%End If%>
	<input type="hidden" name="hidUriageDate">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

	<%'☆☆画面遷移用hidden項目☆☆
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg)%>

</form>

<%'InnerHTML作成JavaScript関数
Call asInnerHtmlJavaScript()%>

<%
End Sub
%>

<%
Sub asInnerHtmlJavaScript()
'************************************************************************
'*  関数名　　　: Sub asInnerHtmlJavaScript()
'*  機能概要　　: InnerHTML作成JavaScript関数
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCalStartYear
Dim xCalEndYear

	If Trim(CStr(Session("ComType"))) <> Cstr(CON_ASPIT) Then
		xCalStartYear = Cint(left(apstrDefDay,4)) - URIAGE_YEARRANGE_PREV
		xCalEndYear   = Cint(left(apstrDefDay,4))
	Else
		xCalStartYear = ""
		xCalEndYear   = ""
	End If
%>
<script Language="JavaScript">
<!--

//対象期間HTML作成関数
function afInnerHtml(){

	var jHtml

	if (document.frmKensaku.rdoHyoji[0].checked== true){

		jHtml = ''
<%If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then%>
		jHtml = jHtml + '<select name="TaisyoYear" class="selNum4">'
	<%for xIdx = Cint(apstrNendo) - URIAGE_YEARRANGE_PREV to Cint(apstrNendo)
		 if xIdx = Cint(apstrDefYear) then %>
		jHtml = jHtml + '<option value="<% = xIdx %>" selected><%= xIdx %></option>'
	<%	 else	%>
		jHtml = jHtml + '<option value="<% = xIdx %>"><%= xIdx %></option>'
	<%   end if
	  next%>
		jHtml = jHtml + '</select>'
<%Else%>
		jHtml = jHtml + '<input type="text" id="idFromYear" name="TaisyoYear" class="txtNum4" maxlength="4" value="<%= Cint(apstrDefYear) %>">'
<%End If%>
		jHtml = jHtml + '&nbsp;年度&nbsp;'
		
		$("#idHyojiKikan").html(jHtml);
	
	}else{

		jHtml = ''
<%If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then%>
		jHtml = jHtml + '<select name="selTaisyoDateY" id="idToYear" class="selNum4" onchange="afGetYoubi()">'
	<%for xIdx = xCalStartYear to xCalEndYear
		 if xIdx = Cint(Left(apstrDefDay,4)) then %>
		jHtml = jHtml + '<option value="<% = xIdx %>" selected><%= xIdx %></option>'
	<%	 else	%>
		jHtml = jHtml + '<option value="<% = xIdx %>"><%= xIdx %></option>'
	<%	 end if
	  next%>
		jHtml = jHtml + '</select>'
<%Else%>
		jHtml = jHtml + '<input type="text" id="idToYear" name="selTaisyoDateY" class="txtNum4" maxlength="4" value="<%= Cint(Left(apstrDefDay,4)) %>">'
<%End If%>
		jHtml = jHtml + '&nbsp;年&nbsp;'

		jHtml = jHtml + '<select name="selTaisyoDateM" id="idToMonth" class="selNum2" onchange="afGetYoubi()">'
	<%for xIdx = 1 to 12
		 if xIdx = Cint(Mid(apstrDefDay,6,2)) then %>
		jHtml = jHtml + '<option value="<% = cfZeroFmt(xIdx,2) %>" selected><%= xIdx %></option>'
	<%	 else	%>
		jHtml = jHtml + '<option value="<% = cfZeroFmt(xIdx,2) %>"><%= xIdx %></option>'
	<%	 end if
	  next%>
		jHtml = jHtml + '</select>&nbsp;月&nbsp;'

		jHtml = jHtml + '<select name="selTaisyoDateD" id="idToDay" class="selNum2" onchange="afGetYoubi()">'
	<%for xIdx = 1 to 31
		 if xIdx = Cint(Mid(apstrDefDay,9,2)) then %>
		jHtml = jHtml + '<option value="<% = cfZeroFmt(xIdx,2) %>" selected><%= xIdx %></option>'
	<%	 else	%>
		jHtml = jHtml + '<option value="<% = cfZeroFmt(xIdx,2) %>"><%= xIdx %></option>'
	<%	 end if
	  next%>
		jHtml = jHtml + '</select>&nbsp;日&nbsp;<font id="ifYoubi"></font>&nbsp;'
		jHtml = jHtml + '<img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"'
		jHtml = jHtml + ' onclick='
		jHtml = jHtml + "csSetCalender('idToYear','idToMonth','idToDay','対象期間','',afGetYoubi,'<%= xCalStartYear %>','<%= xCalEndYear %>',10,100);"
		jHtml = jHtml + '>&nbsp;'
	<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
		jHtml = jHtml + '<br>'
	<%End If%>
		jHtml = jHtml + 'を含む週から表示'

		$("#idHyojiKikan").html(jHtml);
		
		afGetYoubi();

	}
}


//-->
</script>
<%
End Sub
%>