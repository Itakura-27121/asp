<!-- kensaku.asp -->
<%
'************************************************************************
'*	ファイル名		: kensaku.asp
'*	機能概要		: 店舗別日次予実表：検索画面を表示
'*	備考			: 
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'*                  : Rev 21.5.24  No.175 FC機能の強化  by 倉元
'************************************************************************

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
Dim apstrGetudo			'今日の月度(YYYYMM)
Dim apintNendo			'今日の年度(YYYY)
Dim apstrDefaultDate	'初期表示年月(YYYYMM)
Dim apintDefaultNendo	'初期表示年度(YYYY)
Dim apstrKitenDate		'基点日
Dim apstrKikanFromDate  '日付範囲From初期日付(初期表示年月の月度開始日)
Dim apstrKikanToDate    '日付範囲To初期日付(初期表示年月の月度終了日)

'画面表示用変数
Dim apblnKingakuKubun	'金額表示区分表示ﾌﾗｸﾞ(True:金額表示区分を表示、False:金額表示区分を非表示)

'画面遷移Cookie用変数
Dim apintCookieSelKigyo      	'企業CD
Dim apintCookieSelTenpo      	'店舗CD
Dim apintCookieRdoPrintType		'出力種類
Dim apintCookieChkOutputRatio	'出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
Dim apintCookieRdoWeekKbn		'週計区分
Dim apintCookieRdoKikan			'対象期間(月度・日付範囲指定)
Dim apintCookieRdoDay			'前年対比(同日・同曜日)
Dim apintCookieRdoUriage     	'表示条件(総売・純売)
Dim apintCookieDefaultDateF		'対象期間From(yyyy/mm)
Dim apintCookieRdoShuturyoku 	'出力内容
Dim apintCookieRdoKingakuKbn	'金額表示区分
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
'*	関数名			: Function afKensakuMain()
'*	機能概要		: 検索部ﾃﾞｰﾀ取得処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************

	afKensakuMain = False

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	apstrComType	  = Trim(CStr(Session("ComType")))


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

	'金額表示区分表示ﾌﾗｸﾞを取得
	apblnKingakuKubun = False
	Select Case Cstr(Session("PROCID"))
		Case P_CON_HONBU , P_CON_SOR , P_CON_SVR
			If Cstr(Session("wk_ComType")) <> Cstr(CON_TENPO) Then
			'本部・ｼﾞｰ・SVRの時、ﾃﾞｰﾀ取得
				If Not afGetKingakuKubun() Then Exit Function
			End If
	End Select

	'画面遷移Cookie変数を取得
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"
	If Not afSetSearchItem() Then Exit Function


	afKensakuMain = True

End Function

Function afGetHiduke()
'************************************************************************
'*	関数名			: Function afGetHiduke()
'*	機能概要		: 決算日取得処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 年度計算修正 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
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
	
	'月度を算出
	Call csGetGetudo(apstrSysDate, apstrKessanD, apstrGetudoFlg, apstrGetudo)
	Call csGetGetudoDate(apstrGetudo, apstrKessanD, apstrGetudoFlg, apstrKitenDate, xKitenTo)
	'年度を算出
	apintNendo = CInt(cfGetTaisyoNendo(apstrGetudo, xKessanM, apstrKessanD, xNendoFlg, apstrGetudoFlg))

	'初期表示基準日を算出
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
	xDefaultDate = cfFormatDateYMD(DateAdd("d" , -1*Cint(xTemp) , apstrSysDate))
	
	'初期表示月度(初期表示基準日が含まれる月度)を算出
	Call csGetGetudo(xDefaultDate, apstrKessanD, apstrGetudoFlg, apstrDefaultDate)
	
	'初期表示年度を算出
	apintDefaultNendo = CInt(cfGetTaisyoNendo(apstrDefaultDate, xKessanM, apstrKessanD, xNendoFlg, apstrGetudoFlg))
	
	'初期表示月度の開始日・終了日を算出（日付範囲指定の初期値用）
	Call csGetGetudoDate(apstrDefaultDate, apstrKessanD, apstrGetudoFlg, apstrKikanFromDate, apstrKikanToDate)
	'日付範囲指定時の期間（To）に初期表示基準日をセット
	apstrKikanToDate = xDefaultDate
	
	'検索条件の年最小値・最大値をセット
	P_CON_MIN_YEAR = (Year(apstrKikanFromDate) - URIAGE_YEARRANGE_PREV)
    P_CON_MAX_YEAR = (Year(apstrKikanFromDate) + 1)
	
	afGetHiduke = True

End function

Function afGetKigyoMaster(ByVal vKigyoCd , ByRef vData)
'************************************************************************
'*	関数名			: Function afGetKigyoMaster()
'*	機能概要		: 企業ﾏｽﾀ情報取得処理
'*	引数			: vKigyoCd : 企業CD
'*					: vData    : 企業ﾏｽﾀ情報(決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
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

Function afGetKingakuKubun()
'************************************************************************
'*	関数名			: Function afGetKingakuKubun()
'*	機能概要		: 金額表示区分の表示ﾌﾗｸﾞを取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp

	afGetKingakuKubun = False

	xSql = ""
	xSql = xSql & " SELECT M_店舗.店舗CD,M_店舗.FC区分"
	xSql = xSql & "   FROM M_店舗"
	If Cstr(Session("PROCID")) = P_CON_HONBU Then
		'本部
		xSql = xSql & "  WHERE M_店舗.企業CD = " & aplngLogonKigyoCd 
		xSql = xSql & "    AND M_店舗.FC区分 = 1"
	Else
		'ｼﾞｰ・SVR
		xSql = xSql & "  INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, 0, 0)
		xSql = xSql & "             ) WK_選択店舗"
		xSql = xSql & "     ON M_店舗.企業CD = WK_選択店舗.企業CD"
		xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
		xSql = xSql & "  WHERE M_店舗.FC区分 = 1"
	End If
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetKingakuKubun(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無しの場合、「金額表示区分」非表示
			apblnKingakuKubun = False

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有りの場合、「金額表示区分」表示
			apblnKingakuKubun = True
	End Select

	afGetKingakuKubun = True

End Function

Function afSetSearchItem()
'************************************************************************
'*	関数名			: Function afSetSearchItem()
'*	機能概要		: 検索条件設定(画面遷移時)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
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
		apintCookieSelKigyo      = xArr("KigyoCd")			'企業名
		apintCookieSelTenpo      = xArr("TenpoCd")			'店舗名
		apintCookieRdoPrintType  = xArr("rdoPrintType")		'帳票種類(0:日次予実表(パターン1) , 2:日次予実表(パターン2) , 1:年間・月次予実表)
		apintCookieChkOutputRatio= xArr("chkYosanZennenHi")	'出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
		apintCookieRdoWeekKbn    = xArr("rdoWeekKbn")		'週計区分
		apintCookieRdoKikan      = xArr("rdoKikan")		    '対象期間(月度・日付範囲)
		apintCookieRdoDay        = xArr("rdoDayWeek")		'前年対比(同日・同曜日)
		apintCookieDefaultDateF  = xArr("selFromYear") & "/" & Right("00" & xArr("selFromMonth"),2)	'対象期間From
		apintCookieRdoUriage     = xArr("rdoUriage")		'表示条件(総売・純売)
		apintCookieRdoShuturyoku = xArr("rdoShuturyoku")	'出力内容
		apintCookieRdoKingakuKbn = xArr("rdoKingakuKbn")	'金額表示区分
		'明細条件
		apintCookieMeisaiKigyo    = xArr("MeisaiselKigyo")	'明細企業CD
		apintCookieMeisaiTenpo    = xArr("MeisaiselTenpo")	'明細店舗CD

		'出力種類のｾｯﾄ
		If CStr(apintCookieRdoPrintType) = "0" Or CStr(apintCookieRdoPrintType) = "2" Or CStr(apintCookieRdoPrintType) = "1" Then
			apintCookieRdoPrintType = CInt(apintCookieRdoPrintType)
		Else
			If CStr(xArr("rdoDateJyoken")) = "2" Then	'表示期間・年度月度日ラジオ（1：年度 2：月度 3：日 ）
				'日次予実表(月度)
				apintCookieRdoPrintType = 0
			Else
				'年間・月次予実表(年度)
				apintCookieRdoPrintType = 1
			End If
		End If
		If apintCookieChkOutputRatio = "true" Then
			apintCookieChkOutputRatio = 1
		Else
			apintCookieChkOutputRatio = 0
		End If

		'週計区分のｾｯﾄ
		If Cstr(apintCookieRdoWeekKbn) = "" Then
			apintCookieRdoWeekKbn = 1
		End If

		'対象期間のセット
		If Cstr(xArr("rdoDateJyoken")) = "3" Then
			'日で渡ってきた場合
			xDate = xArr("selFromYear") & "/" & xArr("selFromMonth") & "/" & xArr("selFromDay")
			'日付かどうか判断
			If IsDate(xDate) = True Then
				'初期表示月度を検索
				Call csGetGetudo(xDate , apstrKessanD , apstrGetudoFlg , apintCookieDefaultDateF)
			End If
		End If
		If Cstr(xArr("selFromYear")) = "" Then
			'年が渡ってきていない場合、初期表示日付をｾｯﾄ
			apintCookieDefaultDateF = apstrDefaultDate
		End If

		'前年対比(同日・同曜日)の再セット
		If Cstr(apintCookieRdoDay) = "" Then
			'値が無い場合、「同曜日」
			apintCookieRdoDay = 2
		End If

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
		If apstrComType <> CON_ASPIT Then
			If CInt(Left(apintCookieDefaultDateF,4)) < CInt(Left(apstrGetudo,4)) - URIAGE_YEARRANGE_PREV _
			 Or CInt(Left(apstrGetudo,4)) + 1 < CInt(Left(apintCookieDefaultDateF,4)) Then
				apintErrCd = 4
				Exit Function
			End If
		End If
	End If


	afSetSearchItem = True

End Function

Sub asMakeKensakuHtml()
'************************************************************************
'*	関数名			: Sub asMakeKensakuHtml()
'*	機能概要		: 検索画面のHTML作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'*                  : Rev 21.5.24  No.175 FC機能の強化  by 倉元
'************************************************************************

Dim xIdx
Dim xTable
Dim xTitle
Dim xField
Dim xField_2
Dim xKigyoTitle
Dim xTenpoRow
Dim xTenpoListSize


	xTable   = "width:100%;"
	xTitle   = "width:80px;"
	xField   = "width:" & cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "310", "340") & "px;"
	xField_2 = "width:auto;"

	xKigyoTitle = ""
	xTenpoRow   = 0
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			xTenpoRow = 9
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case Else
		'本部・店舗・SVR
			If Cstr(Session("wk_ComType")) = CON_TENPO Then
				xField   = "width:auto;"
			Else
			'店舗以外
				xTenpoRow = 10
			End If
	End Select
%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="<%=xTable%>">
    <tr>
		<%'出力内容%>
		<td class="common_search_cell_header" style="<%=xTitle%>" rowspan="2" nowrap>出力種類</td>
		<td class="cell_field" style="<%=xField%>">
			<label for="rdoPrintType_0"><input type="radio" name="rdoPrintType" id="rdoPrintType_0" value="0" checked>日次予実表(パターン1)</label>
			<label for="rdoPrintType_2"><input type="radio" name="rdoPrintType" id="rdoPrintType_2" value="2" checked>日次予実表(パターン2)</label><% = cfIIf(Cstr(Session("wk_ComType")) = CON_TENPO, "", "<br>") %>
			<label for="rdoPrintType_1"><input type="radio" name="rdoPrintType" id="rdoPrintType_1" value="1">年間・月次予実表</label>
		</td>
	<%
	If Cstr(xKigyoTitle) = "" Then
		'本部・店舗・SVR
	%>
		<%'企業名%>
		<input type="hidden" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
	<%
	Else
		'ｼﾞｰ・ｻﾞｰ
	%>
		<td class='common_search_cell_header' style="<%=xTitle%>"><%=xKigyoTitle%></td>
		<td class='cell_field' style="<%=xField_2%>">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%= apintCookieSelKigyo %>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
			<input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
		</td>
	<%
	End If
	If Cstr(xTenpoRow) = "10" Then
		'本部・SVRﾛｸﾞｲﾝ
		If apblnKingakuKubun = True Then
			'FC店舗を持っている場合
			xTenpoListSize = 20
		Else
			xTenpoListSize = 18
		End If
	%>
		<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" style="<%=xTitle%>" rowspan="<%= xTenpoRow %>" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%= xTenpoListSize %>" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			<input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
		</td>
	<%
	ElseIf Cstr(xKigyoTitle) = "" Then
		'店舗ﾛｸﾞｲﾝ
	%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
	<%
	End If
	%>
	</tr>
	<tr>
		<%'出力内容%>
		<td class="cell_field" style="<%=xField%>">
			<input type="checkbox" name="chkOutputRatio" id="idChkRatio" value="1" checked>
			<label for="idChkRatio"><span id="idOutputCheck"></span></label>
		</td>
	<%
	If Cstr(xTenpoRow) = "9" Then
		'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ
		If apblnKingakuKubun = True Then
			'FC店舗を持っている場合
			xTenpoListSize = 18
		Else
			xTenpoListSize = 16
		End If
	%>
		<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" rowspan="<%= xTenpoRow %>" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="<%=xField_2%>" rowspan="<%= xTenpoRow %>">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%= xTenpoListSize %>" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apintCookieSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			<input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
		</td>
	<%
	End If
	%>
	</tr>
	<tr>
		<td class="common_search_cell_header" style="<%=xTitle%>" nowrap>週計区分</td>
		<%'週計区分(週初日・月初)%>
		<td class="cell_field">
			<input type="radio" name="rdoWeekKbn" id="rdoWeekKbn_0" value="0"><label for="rdoWeekKbn_0">週初日</label>
			<input type="radio" name="rdoWeekKbn" id="rdoWeekKbn_1" value="1" checked><label for="rdoWeekKbn_1">月初</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" rowspan="3" nowrap>対象期間</td>
		<%'対象期間(月度・日付範囲)%>
		<td class="cell_field">
			<input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKANSHITEI_GATSUDO %>" value="<%=P_CON_KIKANSHITEI_GATSUDO %>" checked>
			<label for="rdoKikan_<%=P_CON_KIKANSHITEI_GATSUDO %>">月度</label>
			<input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKANSHITEI_RANGE %>" value="<%=P_CON_KIKANSHITEI_RANGE %>">
			<label for="rdoKikan_<%=P_CON_KIKANSHITEI_RANGE %>">日付範囲指定</label>
		</td>
	</tr>
	<tr>
		<%'対象期間(年月From)%>
		<td class="cell_field">
			<%'年度・月度指定部' %>
			<span id="idHyojiKikan"></span>
			<%'日付範囲指定部' %>
			<span id="idHyojiKikan_DateRangeFrom" class="DateRange nodisp">
			    <%'年'%>
			    <%If apstrComType <> CON_ASPIT Then '管理者以外 %>
			        <select size="1" id="idDateRangeFrom_Y" name="selFromYear" style="HEIGHT: 20px; WIDTH: 65px">
						<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKikanFromDate), NULL) %>
					</select>
			    <%Else %>
			        <input type="text" id="idDateRangeFrom_Y" name="selFromYear" class="txtNum4" value="<%=cfYear(apstrKikanFromDate)%>" maxlength="4">
			    <%End If %>
			    年
			    <%'月'%>
			    <select size="1" id="idDateRangeFrom_M" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKikanFromDate), NULL) %>
				</select>
				月
			    <%'日'%>
			    <select size="1" id="idDateRangeFrom_D" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKikanFromDate), NULL) %>
				</select>
				日
				<%'曜日' %>
				<span id="idDateRangeFrom_W"></span>&nbsp;
				<img id="DateRangeFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
				～
			</span>
			<input type="hidden" id="hidHyojiKikanType" />
		</td>
	</tr>
	<tr>
		<%'対象期間(年月日To)※日付範囲指定時に使用%>
		<td class="cell_field">
			<span id="idHyojiKikan_DateRangeTo" class="DateRange nodisp">
			    <%'年'%>
			    <%If apstrComType <> CON_ASPIT Then '管理者以外 %>
			        <select size="1" id="idDateRangeTo_Y" name="selToYear" style="HEIGHT: 20px; WIDTH: 65px">
						<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKikanToDate), NULL) %>
					</select>
			    <%Else %>
			        <input type="text" id="idDateRangeTo_Y" name="selToYear" class="txtNum4" value="<%=cfYear(apstrKikanToDate)%>" maxlength="4">
			    <%End If %>
			    年
			    <%'月'%>
			    <select size="1" id="idDateRangeTo_M" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKikanToDate), NULL) %>
				</select>
				月
			    <%'日'%>
			    <select size="1" id="idDateRangeTo_D" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKikanToDate), NULL) %>
				</select>
				日
				<%'曜日' %>
				<span id="idDateRangeTo_W"></span>&nbsp;
				<img id="DateRangeTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			</span>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header"  nowrap>前年対比</td>
		<%'前年対比(同日・同曜日)%>
		<td class="cell_field">
			<input type="radio" name="rdoDay" id="rdoDay_1" value="1"><label for="rdoDay_1">同日</label>
			<input type="radio" name="rdoDay" id="rdoDay_2" value="2" checked><label for="rdoDay_2">同曜日</label>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;※前年実績
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" style="<%=xTitle%>" nowrap>表示条件</td>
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
	<%
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		'店舗ﾛｸﾞｲﾝ時は非表示　※値は「店舗明細で固定」
	%>
	<tr>
		<%'出力内容%>
		<td class="common_search_cell_header" nowrap>出力内容</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0"><label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1"><label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" checked><label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
	</tr>
	<%
	Else
	%>
		<input type="hidden" name="rdoShuturyoku" value="0">
	<%
	End If
	%>

	<%
	If apblnKingakuKubun = True Then
		'FC店舗を持っている場合
	%>
	<tr>
	<%'金額表示区分%>
		<td class="common_search_cell_header" nowrap>金額表示区分</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoKingakuKbn" id="rdoKingakuKbn_0" checked><label for="rdoKingakuKbn_0">本部仕入金額</label>
			<input type="radio" value="1" name="rdoKingakuKbn" id="rdoKingakuKbn_1"><label for="rdoKingakuKbn_1">店舗仕入金額</label>
		</td>
	</tr>
	<%
	Else
		If Cstr(Session("wk_ComType")) = CON_TENPO Or Cstr(Session("PROCID")) = Cstr(P_CON_SEE) Then
			'店舗・ｼﾞｰの場合は、1:店舗仕入金額 で固定
	%>
		<input type="hidden" name="rdoKingakuKbn" value="1">
	<%
		Else
			'本部・ｻﾞｰ・SVRでFC店舗が存在しない場合は、0:本部仕入金額 で固定
	%>
		<input type="hidden" name="rdoKingakuKbn" value="0">
	<%
		End If
	End If
	%>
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

	<!-- 明細受け渡しhidden項目 -->
	<input type="hidden" id ="hidDefaultDate" name="hidDefaultDate"         value="<%= apstrDefaultDate %>">
	<%'日付初期値' %>
	<input type="hidden" id="hidDefaultKikanFrom"    value="<%= apstrKikanFromDate %>" />
	<input type="hidden" id="hidDefaultKikanTo"     value="<%= apstrKikanToDate %>" />
	
	<%'詳細分析ボタン表示判断用' %>
	<input type="hidden" id="hidDispDetailFlg"    value="<%= 0%>" />

	<!-- 画面遷移Cookie値 -->
	<input type="hidden" name="hidCookieSelKigyo"      value="<%= apintCookieSelKigyo %>">
	<input type="hidden" name="hidCookieSelTenpo"      value="<%= apintCookieSelTenpo %>">
	<input type="hidden" name="hidCookieRdoPrintType"  value="<%= apintCookieRdoPrintType %>">
	<input type="hidden" name="hidCookieChkOutputRatio"value="<%= apintCookieChkOutputRatio %>">
	<input type="hidden" name="hidCookieRdoWeekKbn"    value="<%= apintCookieRdoWeekKbn %>">
	<input type="hidden" name="hidCookieRdoKikan"      value="<%= apintCookieRdoKikan %>">
	<input type="hidden" name="hidCookieRdoDay"        value="<%= apintCookieRdoDay %>">
	<input type="hidden" name="hidCookieRdoUriage"     value="<%= apintCookieRdoUriage %>">
	<input type="hidden" name="hidCookieYearFrom"      value="<%= Left(apintCookieDefaultDateF,4) %>">
	<input type="hidden" name="hidCookieMonthFrom"     value="<%= Right(apintCookieDefaultDateF,2) %>">
	<input type="hidden" name="hidCookieRdoShuturyoku" value="<%= apintCookieRdoShuturyoku %>">
	<input type="hidden" name="hidCookieRdoKingakuKbn" value="<%= apintCookieRdoKingakuKbn %>">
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

	<%'InnerHTML作成JavaScript関数
	Call asInnerHtmlJavaScript%>
</form>

<%
End Sub

Sub asInnerHtmlJavaScript()
'************************************************************************
'*	関数名			: Sub asInnerHtmlJavaScript()
'*	機能概要		: InnerHTML作成JavaScript関数
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 年度計算修正 by 吉村
'************************************************************************
Dim xHtmlNendo
Dim xHtmlGatsudo
Dim xIdx
	'年度HTML
	If apstrComType <> CON_ASPIT Then
		'管理者以外
		xHtmlNendo = "<select name=""TaisyoYearFrom"" class=""selNum4"">"
		For xIdx = apintNendo - URIAGE_YEARRANGE_PREV To apintNendo + 1
			xHtmlNendo = xHtmlNendo & "<option value=""" & xIdx & """" & cfIIf(xIdx = apintDefaultNendo, " selected", "") & ">" & xIdx & "</option>"
		Next
		xHtmlNendo = xHtmlNendo & "</select>"
	Else
		'管理者
		xHtmlNendo = "<input type=""text"" id=""idToYear"" name=""TaisyoYearFrom"" class=""txtNum4"" maxlength=""4"" value=""" & apintDefaultNendo & """>"
	End If
	xHtmlNendo = xHtmlNendo & "&nbsp;年度&nbsp;"
	
	'月度HTML
	If apstrComType <> CON_ASPIT Then
		'管理者以外
		xHtmlGatsudo = "<select id=""idToYear"" name=""TaisyoYearFrom"" class=""selNum4"">"
		For xIdx = CInt(Left(apstrGetudo,4)) - URIAGE_YEARRANGE_PREV To CInt(Left(apstrGetudo,4)) + 1
			xHtmlGatsudo = xHtmlGatsudo & "<option value=""" & xIdx & """" & cfIIf(xIdx = CInt(Left(apstrDefaultDate,4)), " selected", "") & ">" & xIdx & "</option>"
		Next
		xHtmlGatsudo = xHtmlGatsudo & "</select>"
	Else
		'管理者
		xHtmlGatsudo = "<input type=""text"" id=""idToYear"" name=""TaisyoYearFrom"" class=""txtNum4"" maxlength=""4"" value=""" & CInt(Left(apstrDefaultDate,4)) & """>"
	End If
	xHtmlGatsudo = xHtmlGatsudo & "&nbsp;年&nbsp;"
	xHtmlGatsudo = xHtmlGatsudo & "<select id=""idToMonth"" name=""TaisyoMonthFrom"" class=""selNum2"">"
	For xIdx = 1 To 12
		xHtmlGatsudo = xHtmlGatsudo & "<option value=""" & Right("00" & xIdx,2) & """" & cfIIf(xIdx = CInt(Right(apstrDefaultDate,2)), " selected", "") & ">" & xIdx & "</option>"
	Next
	xHtmlGatsudo = xHtmlGatsudo & "</select>&nbsp;月度&nbsp;"
%>
<script Language="JavaScript">
<!--

//対象期間HTML作成関数
function asDateInnerHtml(){
	if ($("input[name=rdoPrintType]:checked").val()==1){
		<%'年間・月次予実表出力時' %>
		$("#idHyojiKikan").html('<% = xHtmlNendo %>');
		
		//ﾗｼﾞｵﾎﾞﾀﾝ制御
		asOutputChkInnerHtml(1);
		$("input[name=rdoDay]").attr("disabled","disabled");
		$("input[name=rdoWeekKbn]").attr("disabled","disabled");
		
		<%'対象期間を『月度』で固定する' %>
		$("#rdoKikan_" + <%=P_CON_KIKANSHITEI_GATSUDO%>).attr('checked', 'checked');
		$("input[name=rdoKikan]").attr("disabled","disabled");
		
		asOnChangeKikanRadio();
		
		$("#hidHyojiKikanType").val(1);
	}else{
	    <%'日次予実表(パターン１,パターン２)出力時' %>
		if ($("#hidHyojiKikanType").val() != 2) {
			$("#idHyojiKikan").html('<% = xHtmlGatsudo %>');
			
			//ﾗｼﾞｵﾎﾞﾀﾝ制御
			asOutputChkInnerHtml();
			$("input[name=rdoDay]").attr("disabled","");
			$("input[name=rdoWeekKbn]").attr("disabled","");
			
			$("input[name=rdoKikan]").attr("disabled","");
			
			$("#hidHyojiKikanType").val(2);
		}
	}
}

//-->
</script>
<%
End Sub
%>
