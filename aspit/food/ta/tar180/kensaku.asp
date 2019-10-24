<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 神田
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
Dim apstrGetudoFlg		'月度ﾌﾗｸﾞ
Dim apstrGetudo			'今日の年月度(YYYYMM)
Dim apstrDefaultDate	'初期表示年月(YYYYMM)
Dim apstrKitenDate		'基点日

'画面遷移Cookie用変数
Dim apintCookieRdoSort       	'表示順
Dim apintCookieSelKigyo      	'企業CD
Dim apintCookieSelTenpo      	'店舗CD
Dim apintCookieRdoGokei			'表示条件(日計・累計)
Dim apintCookieRdoUriage     	'表示条件(総売・純売)
Dim apintCookieRdoDay			'対象期間(同日・同曜日)
Dim apintCookieDefaultDateF		'対象期間From(yyyy/mm)
Dim apintCookieSelDayPerPage	'グラフ表示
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, True) Then
		apintErrCd = 2
		Exit Function
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 3
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 2
		Exit Function
	End If

	'画面遷移Cookie変数を取得
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"
	If Not afSetSearchItem() Then Exit Function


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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
'*Dim xSql		'SQL文字列
'*Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanM	'決算月
Dim xNendoFlg	'年度ﾌﾗｸﾞ
Dim xKitenTo	'基点日To
Dim xDefaultDate'初期日付
Dim xTemp
Dim xCol

	afGetHiduke = False

	'決算月・決算日を抽出
	If afGetKigyoMaster(aplngLogonKigyoCd , xData) = False Then Exit Function
		
	'決算日を求める
	xKessanM       = Right("00" & xData(0,0) , 2)	'決算月
	apstrKessanD   = Right("00" & xData(1,0) , 2)	'決算日
	xNendoFlg      = xData(2,0)						'年度ﾌﾗｸﾞ
	apstrGetudoFlg = xData(3,0)						'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate , apstrKessanD , apstrGetudoFlg , apstrGetudo)
	'年度を検索
	Call csGetGetudoDate(apstrGetudo,apstrKessanD,apstrGetudoFlg,apstrKitenDate,xKitenTo)

	'初期表示日付を算出
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		'本部
		xCol = 4
	Else
		'店舗
		xCol = 5
	End If
	
	If xData(xCol,0) = "" Or IsNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	xDefaultDate = Format(DateAdd("d" , -1*Cint(xTemp) , apstrSysDate) , "yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(xDefaultDate , apstrKessanD , apstrGetudoFlg , apstrDefaultDate)
	
	afGetHiduke = True

End function
%>

<%
Function afGetKigyoMaster(ByVal vKigyoCd , ByRef vData)
'************************************************************************
'*  関数名　　　: Function afGetKigyoMaster()
'*  機能概要　　: 企業ﾏｽﾀ情報取得処理
'*  引数　　　　: vKigyoCd : 企業CD
'*  　　　　　　: vData    : 企業ﾏｽﾀ情報(決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetKigyoMaster = False

	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & "   LEFT JOIN M_企業修正"
	xSql = xSql & "     ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  WHERE M_企業.企業CD = " & vKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,vData,True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKigyoMaster(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetKigyoMaster = True

End Function
%>

<%
Function afSetSearchItem()
'************************************************************************
'*  関数名　　　: Function afSetSearchItem()
'*  機能概要　　: 検索条件設定(画面遷移時)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL
Dim xDate
Dim xUriageDate
Dim xData()

	afSetSearchItem = False

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	If Request("hidBackflg") <> "" Then
	    xBackFlg = Request("hidBackflg")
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
		apintCookieRdoSort       = xArr("rdoSortOrder180")	'表示順
		apintCookieSelKigyo      = xArr("KigyoCd")			'企業名
		apintCookieSelTenpo      = xArr("TenpoCd")			'店舗名
		apintCookieRdoGokei      = xArr("rdoDayTotal")		'表示条件(日計・累計)
		apintCookieRdoUriage     = xArr("rdoUriage")		'表示条件(総売・純売)
		apintCookieRdoDay        = xArr("rdoDayWeek")		'対象期間(同日・同曜日)
		apintCookieDefaultDateF  = xArr("selFromYear") & "/" & xArr("selFromMonth")	'対象期間From
		apintCookieSelDayPerPage = xArr("selPage")			'グラフ表示
		apintCookieRdoShuturyoku = xArr("rdoShuturyoku")	'出力内容
		'明細条件
		apintCookieMeisaiKigyo    = xArr("MeisaiselKigyo")	'明細企業CD
		apintCookieMeisaiTenpo    = xArr("MeisaiselTenpo")	'明細店舗CD

		'明細企業CDが無い場合、ﾛｸﾞｲﾝ企業CDをｾｯﾄ
		If Cstr(apintCookieMeisaiKigyo) = "" Then
			apintCookieMeisaiKigyo = aplngLogonKigyoCd
		End If

		'対象期間のセット
		If Cstr(xArr("rdoDateJyoken")) = "3" Then
			'日で渡ってきた場合
			xDate = xArr("selFromYear") & "/" & xArr("selFromMonth") & "/" & xArr("selFromDay")
			'日付かどうか判断
			If IsDate(xDate) = True Then
				'決算月・決算日を抽出
				If afGetKigyoMaster(apintCookieMeisaiKigyo , xData) = False Then Exit Function
				'初期表示月度を検索
				Call csGetGetudo(Cstr(xDate) , Right("00" & xData(1,0) , 2) , xData(3,0) , apintCookieDefaultDateF)
			End If
		End If
		If Cstr(xArr("selFromYear")) = "" Then
			'年が渡ってきていない場合、初期表示日付をｾｯﾄ
			apintCookieDefaultDateF = apstrDefaultDate
		End If

		'対象期間(同日・同曜日)の再セット
		If Cstr(apintCookieRdoDay) = "" Then
			'値が無い場合、「同日」
			apintCookieRdoDay = 1
		End If

		'グラフ表示値が存在しているかチェック
		If Cstr(apintCookieSelDayPerPage) = "" Then
			'存在しない時、画面初期値をセット
			apintCookieSelDayPerPage = 31
		End If
		'グラフ表示値が範囲内かどうかチェック
		If Cint(apintCookieSelDayPerPage) > 31 Then
			'範囲外の場合、画面初期値をセット
			apintCookieSelDayPerPage = 31
		End If

	End If


	'予算実績表(週別)からﾘﾝｸ時
	If Cstr(Request("hidUriageDate")) <> "" Then
		'決算月・決算日を抽出
		If afGetKigyoMaster(apintCookieMeisaiKigyo , xData) = False Then Exit Function
		'初期表示月度を検索
		Call csGetGetudo(Cstr(Request("hidUriageDate")) , Right("00" & xData(1,0) , 2) , xData(3,0) , apintCookieDefaultDateF)
	End If

	'予算実績表(月別)からﾘﾝｸ時
	If Cstr(Request("hidTukiBetuY")) <> "" And Cstr(Request("hidTukiBetuM")) <> "" Then
		apintCookieDefaultDateF = Cstr(Request("hidTukiBetuY")) & "/" & Right("00" & Cstr(Request("hidTukiBetuM")) ,2)
	End If


	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)

	'初期設定(企業CD・店舗CD)
	If Cstr(apintCookieSelKigyo) = "" Then
		apintCookieSelKigyo = 0
	End If
	If Cstr(apintCookieSelTenpo) = "" Then
		apintCookieSelTenpo = 0
	End If


	'画面遷移時で、初期表示日付が範囲内に存在しているかﾁｪｯｸ
	If Cstr(apintCookieDefaultDateF) <> "" Then
		If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
			If CInt(Left(apintCookieDefaultDateF,4)) < CInt(Left(apstrGetudo,4)) - URIAGE_YEARRANGE_PREV _
			 Or CInt(Left(apstrGetudo,4)) < CInt(Left(apintCookieDefaultDateF,4)) Then
				apintErrCd = 4
				Exit Function
			End If
		End If
	End If


	afSetSearchItem = True

End Function
%>

<%
Sub asMakeKensakuHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeKensakuHtml()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTable
Dim xTitle
Dim xField
Dim xField_2
Dim xKigyoTitle
Dim xTenpoRow


	xTable   = "width:100%;"
	xTitle   = "width:80px;"
	xField   = "width:300px;"
	xField_2 = "width:auto;"

	xKigyoTitle = ""
	xTenpoRow   = 0
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			xTenpoRow = 6
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case Else
		'本部・店舗・SVR
			If Cstr(Session("wk_ComType")) <> CON_TENPO Then
			'店舗以外
				xTenpoRow = 7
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
			<input type="radio" name="rdoSort" id="rdoSort_1" value="1" checked><label for="rdoSort_1">日順</label>
			<input type="radio" name="rdoSort" id="rdoSort_2" value="2"><label for="rdoSort_2">金額順</label>
			<input type="radio" name="rdoSort" id="rdoSort_3" value="3"><label for="rdoSort_3">客数順</label>
		</td>
	<%If Cstr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
	<%'企業名%>
			<input type="hidden" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
	<%Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
		<td class='common_search_cell_header' style="<%=xTitle%>"><%=xKigyoTitle%></td>
		<td class='cell_field' style="<%=xField_2%>">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%= apintCookieSelKigyo %>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
	<%End If%>
	<%If Cstr(xTenpoRow) = "7" Then'本部・SVRﾛｸﾞｲﾝ%>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" style="<%=xTitle%>" rowspan="<%= xTenpoRow %>">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="14" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	<%ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
	<%End If%>
	</tr>
	<tr>
		<td class="common_search_cell_header" style="<%=xTitle%>" rowspan="2">表示条件</td>
	<%'表示条件(日計・累計)%>
		<td class="cell_field">
			<input type="radio" name="rdoGokei" id="rdoGokei_0" value="0" checked><label for="rdoGokei_0">日計</label>
			<input type="radio" name="rdoGokei" id="rdoGokei_1" value="1"><label for="rdoGokei_1">累計</label>
		</td>
	<%If Cstr(xTenpoRow) = "6" Then'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" rowspan="<%= xTenpoRow %>">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="12" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	<%End If%>
	</tr>
	<tr>
	<%'表示条件(純売・総売)%>
		<td class="cell_field">
			<input type="radio" name="rdoUriage" id="rdoUriage_1" value="1" checked><label for="rdoUriage_1">純売上(税込)</label>
			<input type="radio" name="rdoUriage" id="rdoUriage_2" value="2"><label for="rdoUriage_2">純売上(税抜)</label>
		<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
			<br>
		<%End If%>
			<input type="radio" name="rdoUriage" id="rdoUriage_3" value="3"><label for="rdoUriage_3">総売上(税込)</label>
			<input type="radio" name="rdoUriage" id="rdoUriage_4" value="4"><label for="rdoUriage_4">総売上(税抜)</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" rowspan="2">対象期間</td>
	<%'対象期間(同日・同曜日)%>
		<td class="cell_field">
			<input type="radio" name="rdoDay" id="rdoDay_1" value="1" checked><label for="rdoDay_1">同日</label>
			<input type="radio" name="rdoDay" id="rdoDay_2" value="2"><label for="rdoDay_2">同曜日</label>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;※前年実績
		</td>
	</tr>
	<tr>
	<%'対象期間(年月From)%>
		<td class="cell_field">
	<%If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then%>
			<select name="TaisyoYearFrom" class="selNum4">
		<%For xIdx = CInt(Left(apstrGetudo,4)) - URIAGE_YEARRANGE_PREV To CInt(Left(apstrGetudo,4))%>
			<%If xIdx = CInt(Left(apstrDefaultDate,4)) Then%>
				<option value="<%= xIdx %>" selected><%=xIdx%></option>
			<%Else%>	
				<option value="<%= xIdx %>"><%=xIdx%></option>
			<%End If%>			
		<%Next%>
			</select>
	<%Else%>
			<input type="text" id="idToYear" name="TaisyoYearFrom" class="txtNum4" maxlength="4" value="<%= CInt(Left(apstrDefaultDate,4)) %>">
	<%End If%>
			&nbsp;年&nbsp;
			<select name="TaisyoMonthFrom" class="selNum2">
		<%For xIdx = 1 To 12%>
			<%If xIdx = CInt(Right(apstrDefaultDate,2)) Then%>
				<option value="<%= Right("00" & xIdx,2) %>" selected><%=xIdx%></option>
			<%Else%>									
				<option value="<%= Right("00" & xIdx,2) %>"><%=xIdx%></option>
			<%End If%>	 	
		<%Next%>
			</select>&nbsp;月度&nbsp;
		</td>
	</tr>
	<tr>
	<%'グラフ表示SelectBox%>
		<td class="common_search_cell_header">グラフ表示</td>
		<td class="cell_field">１頁&nbsp;
			<select name="selDayPerPage" class="selNum2">
			<%For xIdx = 1 To 31%>
				<option value="<%=xIdx%>" <%If xIdx = 31 Then Response.Write("selected") End If%>><%=xIdx%></option>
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

	<!-- 画面遷移Cookie値 -->
	<input type="hidden" name="hidCookieRdoSort"       value="<%= apintCookieRdoSort %>">
	<input type="hidden" name="hidCookieSelKigyo"      value="<%= apintCookieSelKigyo %>">
	<input type="hidden" name="hidCookieSelTenpo"      value="<%= apintCookieSelTenpo %>">
	<input type="hidden" name="hidCookieRdoGokei"      value="<%= apintCookieRdoGokei %>">
	<input type="hidden" name="hidCookieRdoUriage"     value="<%= apintCookieRdoUriage %>">
	<input type="hidden" name="hidCookieRdoDay"        value="<%= apintCookieRdoDay %>">
	<input type="hidden" name="hidCookieYearFrom"      value="<%= Left(apintCookieDefaultDateF,4) %>">
	<input type="hidden" name="hidCookieMonthFrom"     value="<%= Right(apintCookieDefaultDateF,2) %>">
	<input type="hidden" name="hidCookieSelDayPerPage" value="<%= apintCookieSelDayPerPage %>">
	<input type="hidden" name="hidCookieRdoShuturyoku" value="<%= apintCookieRdoShuturyoku %>">
	<input type="hidden" name="hidCookieMeisaiKigyo"   value="<%= apintCookieMeisaiKigyo %>">
	<input type="hidden" name="hidCookieMeisaiTenpo"   value="<%= apintCookieMeisaiTenpo %>">
	<%If Cstr(apintCookieMeisaiKigyo) <> "" And Cstr(apintCookieMeisaiTenpo) <> "" Then%>
		<input type="hidden" name="selMeisaiTenpo"      value="<%= cfZeroFmt(Clng(apintCookieMeisaiKigyo),8) & cfZeroFmt(Clng(Right(apintCookieMeisaiTenpo,5)),5) %>">
	<%Else%>
		<input type="hidden" name="selMeisaiTenpo"      value="">
	<%End If%>

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

	<%'☆☆画面遷移用hidden項目☆☆
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg)%>

</form>

<%
End Sub
%>
