<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kesaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.26 新規作成 by 池松
'*  　　　　　　: Rev 12.1.23 出力レイアウト追加 by 神田
'*  　　　　　　: Rev 13.1.15 直営FC別売上表示機能追加 by 神田
'*              : Rev 15.1.5  計出力内容の追加  by 内田
'*              : Rev 21.1.19  No.223 売上モジュールにおける仕入価格表示の改修（s-1097） by 鈴木
'*              : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'■変数宣言
Dim apstrSysDate			'ｼｽﾃﾑ日付
Dim apstrDefYear			'初期値(システム日付)-xTemp日(年)
Dim apstrDefMonth			'初期値(システム日付)-xTemp日(月)
Dim apstrDefDay				'初期値(システム日付)-xTemp日(日)

Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrKitenbi			'基点日
Dim apintSyuS				'週初日
Dim apintSyuY				'週初曜日
'画面表示用変数
Dim apblnKingakuKubun		'金額表示区分表示ﾌﾗｸﾞ(True:金額表示区分を表示、False:金額表示区分を非表示)
Dim apblnFcTenpoDisplay		'FC店舗の存在ﾌﾗｸﾞ(True:本部ﾛｸﾞｲﾝでFC店舗が存在、False:それ以外)

' --- 検索条件 ---
Dim apintJyoken				'対象期間(年/月/日)
Dim apintKikan				'対象期間範囲(単日/範囲)
Dim apstrFromYear			'対象期間(FROM)年(日度)
Dim apstrFromMonth			'対象期間(FROM)月(日度)
Dim apstrFromDay			'対象期間(FROM)日(日度)
Dim apstrToYear				'対象期間(TO)年(日度)
Dim apstrToMonth			'対象期間(TO)月(日度)
Dim apstrToDay				'対象期間(TO)日(日度)
Dim apstrFromGetuY			'対象期間(FROM)月(月度)
Dim apstrFromGetuM			'対象期間(FROM)日(月度)
Dim apstrToGetuY			'対象期間(TO)月(月度)
Dim apstrToGetuM			'対象期間(TO)日(月度)
Dim apstrFromNenY			'対象期間(FROM)年(年度)
Dim apstrToNenY				'対象期間(TO)年(年度)
Dim apstrSysNendo			'システム日付の年度[yyyy]
Dim apstrSysGatsudo			'システム日付の月度[yyyy/mm]

Dim apintSort               '出力順
Dim apintUriage             '表示条件
Dim apstrSelPage            'ｸﾞﾗﾌ表
Dim apintWeekKikan          '対象期間(同日/同曜日)

Dim apstrKigyoInit          '企業選択初期値(ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ時)
Dim apstrKigyoCd            '企業CD(明細表示店舗特定用)
Dim apstrNendo              '年度(ｾﾚｸﾄﾎﾞｯｸｽ範囲指定用)

Dim apintOutputPattern		'出力種類[1:パターン1 2:パターン2]
Dim apintKingakuKbn			'金額表示区分
Dim apintSumKigyo           '計出力内容：企業計[0:非表示 1:表示]
Dim apintTotal              '計出力内容：総合計[0:非表示 1:表示]

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount		'Cookieｶｳﾝﾄ
Dim apstrDispCount			'画面遷移回数
Dim apstrSeniMotoURL		'遷移元URL
Dim apintKensakuFlg			'次画面検索ﾌﾗｸﾞ

'TODO:参照期間用変数（このコメントは削除します）
'TODO:使わなくなった変数は削除すること！！（このコメントは削除します）
'参照期間用項目
Dim apstrLimitMessage       '参照期間メッセージ
Dim aplngLimitNendo         '下限年度(yyyy)
Dim aplngLimitGatsudo       '下限月度(yyyy/MM)
Dim aplngLimitDate          '下限日付(yyyy/MM/dd)
Dim aplngLimitGatsudoY      '年（月度）(yyyy)
Dim aplngLimitDateY         '年（日付）(yyyy)
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xCnt		'件数
	Dim xData()		'決算ﾃﾞｰﾀ
    Dim xNendoFlg	'年度フラグ
    Dim xGetudo     '月度
    Dim xTemp
    Dim xCol
    Dim xTo
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =     "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初曜日,週初日,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintErrorCd = 1
		Exit Function
	Case SQL_SUCCESS
	End Select
		
	'決算日・週初曜日などを求める
	apstrKessanM = right("00" & CLng(xData(0,0)),2)  '決算日
	apstrKessanD = right("00" & CLng(xData(1,0)),2)  '決算月
	apintSyuS = xData(5,0)				    		 '週初日
	apintSyuY = xData(4,0)					    	 '週初曜日
	xNendoFlg = CInt(xData(2,0))				     '年度ﾌﾗｸﾞ
	apintGetudoFlg = CInt(xData(3,0))				 '月度ﾌﾗｸﾞ
	

	'月度を検索
	Call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,xGetudo)
	'基点日取得
	Call csGetGetudoDate(xGetudo,apstrKessanD,apintGetudoFlg,apstrKitenbi,xTo)
	'年度を取得
	apstrNendo = cfGetTaisyoNendo(xGetudo,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	If apintKbn = "1" Then
		xCol = 6
	Else
		xCol = 7
	End If
	
	If xData(xCol,0)="" Or isNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	apstrDefDay = Format(DateAdd("d",-1*CInt(xTemp),apstrSysDate),"yyyy/mm/dd")
	
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)

	'システム日付の年度・月度を取得
	Call csGetGetudo(apstrSysDate, apstrKessanD, apintGetudoFlg, apstrSysGatsudo)
	apstrSysNendo = cfGetTaisyoNendo(apstrSysGatsudo, apstrKessanM, apstrKessanD, xNendoFlg, apintGetudoFlg)

	afGetHiduke = True

End Function
%>

<%
Function afGetKingakuKubun()
'************************************************************************
'*  関数名　　　: Function afGetKingakuKubun()
'*  機能概要　　: 金額表示区分の表示ﾌﾗｸﾞを取得
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.1.23 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp

	afGetKingakuKubun = False

	'初期値は「金額表示区分」非表示
	apblnKingakuKubun = False

	If CStr(Session("wk_ComType")) = CON_TENPO Or CStr(apintFcKbn) = "1" Then
		'店舗・ジーログイン
	Else
		'本部・ザー・SVRログイン
		xSql = ""
		xSql = xSql & " SELECT M_店舗.店舗CD,M_店舗.FC区分"
		xSql = xSql & "   FROM M_店舗"
		If Cstr(Session("wk_ComType")) = CON_HONBU Then
			'本部
			xSql = xSql & "  WHERE M_店舗.企業CD = " & aplngKigyoCd 
			xSql = xSql & "    AND M_店舗.FC区分 = 1"
		Else
			'SVR
			xSql = xSql & "  INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, 0, 0)
			xSql = xSql & "             ) WK_選択店舗"
			xSql = xSql & "     ON M_店舗.企業CD = WK_選択店舗.企業CD"
			xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
			xSql = xSql & "  WHERE M_店舗.FC区分 = 1"
		End If
		Select Case cfGetSearchData(xSql, xTemp, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afGetKingakuKubun(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrorCd = SQL_NG
				Exit Function

			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無しの場合、「金額表示区分」非表示
				apblnKingakuKubun = False

			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有りの場合、「金額表示区分」表示
				apblnKingakuKubun = True
		End Select
	End If

	afGetKingakuKubun = True

End Function
%>

<%
Function afCheckFcTenpo()
'************************************************************************
'*  関数名　　　: Function afCheckFcTenpo()
'*  機能概要　　: FC店舗が存在しているか取得
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.1.15 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp

	afCheckFcTenpo = False

	'初期値は「FC店舗存在無し」
	apblnFcTenpoDisplay = False

	If CStr(Session("wk_ComType")) = CON_HONBU And CStr(apintFcKbn) = "0" Then
		'本部ログイン
		xSql = ""
		xSql = xSql & " SELECT M_店舗.店舗CD, M_店舗.真FC区分"
		xSql = xSql & "   FROM M_店舗"
		xSql = xSql & "  WHERE M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND M_店舗.真FC区分 = 1"
		xSql = xSql & "    AND ( M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xSql = xSql & "          OR "
		xSql = xSql & "          (M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD = 0) "
		xSql = xSql & "        ) "
		Select Case cfGetSearchData(xSql, xTemp, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afCheckFcTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrorCd = SQL_NG
				Exit Function

			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無しの場合、「FC店舗存在無し」
				apblnFcTenpoDisplay = False

			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有りの場合、「FC店舗存在」
				apblnFcTenpoDisplay = True
		End Select
	Else
		'ジー・ザー・SVRログイン
	End If

	afCheckFcTenpo = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成  by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	If request("hidBackflg") <> "" Then
	    xBackFlg = request("hidBackflg")
	Else
	    xBackFlg = 0
	End If
	
	'遷移元URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより検索条件を取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL       = xArr("hidSeniMot")       '遷移元URL
		apintJyoken    = xArr("rdoDateJyoken")	  '年/月/日
		apintKikan     = xArr("rdoDateKikan")	  '単日/範囲
		apintWeekKikan = xArr("rdoDayWeek")		  '同日/同曜日
		
		apstrFromNenY   = xArr("selFromYear")
		apstrFromGetuY  = xArr("selFromYear")
		apstrFromGetuM  = xArr("selFromMonth")
		apstrFromYear   = xArr("selFromYear")
		apstrFromMonth  = xArr("selFromMonth")
		apstrFromDay    = xArr("selFromDay")
		
		If apintKikan = 2 Then
			apstrToGetuY  = xArr("selToYear")
			apstrToGetuM  = xArr("selToMonth")
			apstrToNenY   = xArr("selToYear")
			apstrToYear   = xArr("selToYear")
			apstrToMonth  = xArr("selToMonth")
			apstrToDay    = xArr("selToDay")
		End If

		apintSort       = xArr("rdoSortOrder230")		'表示順
		If xBackFlg <> 1 Then
			'他画面(売上報告書)から遷移した場合
			apintSort = CStr(xArr("rdoSort_uri"))
			If CStr(apintSort) = "4" Then
			'直営／ＦＣ別で遷移した場合
				apintSort= "3"
			ElseIf CStr(apintSort) = "3" Then
			'店舗別別で遷移した場合
				apintSort= ""
			End If
		End If

		apintUriage     = xArr("rdoUriage")				'表示条件
		apstrSelPage    = xArr("selPage")				'ｸﾞﾗﾌ表示
		apstrKigyoInit  = xArr("KigyoCd")				'選択企業CD
		apstrKigyoCd    = xArr("MeisaiselKigyo")		'抽出対象企業CD
		apintKensakuFlg = xArr("nextSearchExecuteFlg")	'検索ﾌﾗｸﾞ
		apintOutputPattern = xArr("rdoOutputPattern")	'出力種類[1:パターン1 2:パターン2]
		apintKingakuKbn    = xArr("rdoKingakuKbn")		'金額表示区分
		apintSumKigyo   = xArr("chkSumKigyo")	        '企業計[0:非表示 1:表示]
		apintTotal      = xArr("chkTotal")	            '総合計[0:非表示 1:表示]

	End If
	
	'設定値が空の場合、初期値を設定
	If apintJyoken = ""		Then apintJyoken = 3		   End If '日度
	If apintKikan = ""		Then apintKikan = 2			   End If '範囲
	If apintSort = ""       Then apintSort = 1             End If 'ソート順(地区別)
	If apintUriage = ""     Then apintUriage = 1           End If '表示条件
	If apintWeekKikan = ""  Then apintWeekKikan = 2        End If '対象期間(前年比較)
	If apstrSelPage = ""    Then apstrSelPage = 40         End If 'グラフ表示
	'SelectBoxのMax値より大きい値が入ってきた場合も、初期値を設定する
	If CInt(apstrSelPage) > 50 Then
		apstrSelPage = 40
	End If 
	If apintOutputPattern = "" Then apintOutputPattern = 1 End If '出力種類[1:パターン1 2:パターン2]
	If apintKingakuKbn = ""    Then apintKingakuKbn = 0    End If '金額表示区分[0:本部仕入金額 1:店舗仕入金額]
	If apintSumKigyo = ""   Then apintSumKigyo = 1         End If '企業計[0:非表示 1:表示]
	If apintTotal = ""      Then apintTotal = 1            End If '総合計[0:非表示 1:表示]

	
	'対象期間日付初期値設定
	If apstrFromNenY = ""   Then apstrFromNenY = apstrDefYear End If
	If apstrToNenY = ""		Then apstrToNenY = apstrDefYear   End If
	If apstrFromGetuY = ""  Then apstrFromGetuY = Left(apstrDefMonth, 4) End If
	If apstrFromGetuM = ""  Then apstrFromGetuM = Right(apstrDefMonth, 2) End If
	If apstrToGetuY = ""    Then apstrToGetuY = Left(apstrDefMonth, 4) End If
	If apstrToGetuM = ""    Then apstrToGetuM = Right(apstrDefMonth, 2) End If
	If apstrFromYear = ""   Then apstrFromYear = Left(apstrDefDay, 4) End If
	If apstrFromMonth = ""  Then apstrFromMonth = Mid(apstrDefDay, 6, 2) End If
	If apstrFromDay = ""    Then apstrFromDay = Right(apstrDefDay, 2) End If
	If apstrToYear = ""     Then apstrToYear = Left(apstrDefDay, 4) End If
	If apstrToMonth = ""    Then apstrToMonth = Mid(apstrDefDay, 6, 2) End If
	If apstrToDay = ""      Then apstrToDay = Right(apstrDefDay, 2) End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
		 
End Sub
%>

<%
Function afGetLimitDate()
'************************************************************************
'*  関数名      : Function afGetLimitDate
'*  機能概要    : 参照期間の取得処理
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    Dim xResultCode
    Dim xReferLimitDate
    afGetLimitDate = False
    xResultCode = cfGetReferLimitDateByKey_ForKigyoUser("tar230", xReferLimitDate)
    Select Case xResultCode
    Case SQL_SUCCESS, SQL_DATA_NONE
        'SQL_OK
        If xReferLimitDate.LimitDate <> "" Then
            '参照期間の開始日付が空でない場合
            'TODO:必要なくなった処理は削除すること！！！
            '参照期間メッセージを設定
            apstrLimitMessage = xReferLimitDate.LimitText
            '下限年度を設定(yyyy)
            aplngLimitNendo = xReferLimitDate.LimitNendo
            '下限月度を設定(yyyy/MM)
            aplngLimitGatsudo = xReferLimitDate.LimitGatsudo
            '下限日付を設定(yyyy/MM/dd)
            aplngLimitDate = xReferLimitDate.LimitDate
            '年（月度）を設定(yyyy)
            aplngLimitGatsudoY = Left(aplngLimitGatsudo, 4)
            '年（日付）を設定(yyyy)
            aplngLimitDateY = Left(aplngLimitDate, 4)
        End If
    Case Else
        'SQL_NG
    'TODO:ここの処理の変数等も宣言しておく（このコメントは削除します）
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    afGetLimitDate = True
End Function
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
Dim xKigyoTitle
Dim xIdx

	xKigyoTitle = "企業名"
	If apintFcKbn = 1 Then
		xKigyoTitle = xKigyoTitle & "(R)"
	ElseIf apintFcKbn = 2 Then
		xKigyoTitle = xKigyoTitle & "(E)"
	End If
	
	'検索条件を設定
	Call asSetSearchItem()
%>
<!--HTML本文開始-->
  <form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
		method="POST" onsubmit="return false">
  <!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
    <table align="left" class="tbl_radius tbl_border" style="width:100%;">
	  <colgroup>
	    <col width="110px"  />
	    <col />
	  </colgroup>
	<!-- 表示順 -->
	  <tr>
	    <td class="common_search_cell_header">表示順</td>
		<td class="cell_field">
			<input type="radio" value="1" id="rdoSort_1" name="rdoSort" <% If CInt(apintSort) = 1 Then %>checked <% End If %>>
				<label for="rdoSort_1">地区別</label>
			<input type="radio" value="2" id="rdoSort_2" name="rdoSort" <% If CInt(apintSort) = 2 Then %>checked <% End If %>>
				<label for="rdoSort_2">業態別</label>
	<%	If apblnFcTenpoDisplay Then%>
			<input type="radio" value="3" id="rdoSort_3" name="rdoSort" <% If CInt(apintSort) = 3 Then %>checked <% End If %>>
				<label for="rdoSort_3">直営／ＦＣ別</label>
	<%	End If%>
		</td>
	  </tr>
	<!-- 表示条件 -->
	  <tr>
	    <td class="common_search_cell_header">表示条件</td>
		<td class="cell_field">
			<input type="radio" value="1" id="rdoUriage_1" name="rdoUriage" <% If CInt(apintUriage) = 1 Then %>checked <% End If %>>
				<label for="rdoUriage_1">純売上(税込)</label>
			<input type="radio" value="2" id="rdoUriage_2" name="rdoUriage" <% If CInt(apintUriage) = 2 Then %>checked <% End If %>>
				<label for="rdoUriage_2">純売上(税抜)</label>
			<input type="radio" value="3" id="rdoUriage_3" name="rdoUriage" <% If CInt(apintUriage) = 3 Then %>checked <% End If %>>
				<label for="rdoUriage_3">総売上(税込)</label>
			<input type="radio" value="4" id="rdoUriage_4" name="rdoUriage" <% If CInt(apintUriage) = 4 Then %>checked <% End If %>>
				<label for="rdoUriage_4">総売上(税抜)</label>
		</td>
	  </tr>
	<!-- グラフ表示 -->
	  <tr>
	    <td class="common_search_cell_header">グラフ表示</td>
	    <td class="cell_field">
	      １頁&nbsp;
		  <select size="1" name="selDayPerPage" style="width:50px">
		      <%For xIdx = 1 To 50%>
			      <option value="<%=xIdx%>" <%If xIdx = CInt(apstrSelPage) Then Response.Write("selected") End If%>><%=xIdx%>
			      </option>
			  <%Next%>
		  </select>&nbsp;行
	    </td>
	  </tr>
	
<% If apintFcKbn = 1 or apintFcKbn = 2 Then %>
    <!-- 企業名(ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時のみ) -->
      <tr>
		<td class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field">
		  <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrKigyoInit%>">
	      <select id="idKigyoSelector" name='selKigyoList' class='sel_100per'></select>
		</td>
      </tr>
<% End If %>

	<!-- 対象期間(年度/月度/日) -->
	  <tr>
		<td class="common_search_cell_header" rowspan="5">対象期間</td>
    <!-- 対象期間(年月日) -->
		<td class="cell_field">
<%		    Call csDateJyokenHtml(Cint(apintJyoken)) %>
		</td>
	  </tr>
   <!-- 対象期間(同日/同曜日) -->
	  <tr>
	    <td class="cell_field">
<%		    Call csWeekDayJyokenHtml(CInt(apintWeekKikan)) %>
		</td>
	  </tr>
	<!-- 対象期間(単日/範囲) -->
	  <tr>
		<td class="cell_field">
<%		    Call csDateKikanHtml(Cint(apintKikan)) %>
        </td>
      </tr>
	<!-- 対象期間(FROM) -->
	  <tr>
	    <td class="cell_field">
            <%'TODO:対象期間「年」のカレンダー表示（このコメントは削除します） %>
            <%'TODO:コメントアウトした処理は最終的に処理事削除すること！！（このコメントは削除します） %>
		    <%'Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  'apstrFromYear, apstrFromMonth, apstrFromDay, _
								  'CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象From")%>
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  CInt(Left(apstrSysDate,4)), aplngLimitDateY, 10, 100, "対象From")%>
		</td>
	  </tr>
	<!-- 対象期間(TO) -->
	  <tr>
	    <td class="cell_field">
            <%'TODO:対象期間「年」のカレンダー表示（このコメントは削除します） %>
            <%'TODO:コメントアウトした処理は最終的に処理事削除すること！！（このコメントは削除します） %>
		    <%'Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								  'apstrToYear, apstrToMonth, apstrToDay, _
								  'CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象To")%>
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								  apstrToYear, apstrToMonth, apstrToDay, _
								  CInt(Left(apstrSysDate,4)), aplngLimitDateY, 10, 100, "対象To")%>
		</td>
	  </tr>
	<!-- 出力種類 -->
	  <tr>
	    <td class="common_search_cell_header">出力種類</td>
		<td class="cell_field">
			<input type="radio" value="1" id="rdoOutputPattern_1" name="rdoOutputPattern" <% If CInt(apintOutputPattern) = 1 Then %>checked <% End If %>>
				<label for="rdoOutputPattern_1">パターン1（売上予算、実績、前年実績情報表示）</label>
			<input type="radio" value="2" id="rdoOutputPattern_2" name="rdoOutputPattern" <% If CInt(apintOutputPattern) = 2 Then %>checked <% End If %>>
				<label for="rdoOutputPattern_2">パターン2（人時売上、仕入金額情報表示）</label>
		</td>
	  </tr>
	<!-- 金額表示区分 -->
<%	If apblnKingakuKubun = True Then
	'「金額表示区分」表示%>
	  <tr>
	    <td class="common_search_cell_header">金額表示区分</td>
		<td class="cell_field">
			<input type="radio" value="0" id="rdoKingakuKbn_0" name="rdoKingakuKbn" <% If CInt(apintKingakuKbn) = 0 Then %>checked <% End If %>>
				<label for="rdoKingakuKbn_0">本部仕入金額</label>
			<input type="radio" value="1" id="rdoKingakuKbn_1" name="rdoKingakuKbn" <% If CInt(apintKingakuKbn) = 1 Then %>checked <% End If %>>
				<label for="rdoKingakuKbn_1">店舗仕入金額</label>
		</td>
	  </tr>
<%	Else
	'「金額表示区分」非表示
		If CStr(Session("wk_ComType")) = CON_TENPO Or CStr(apintFcKbn) = "1" Then
			'店舗・ジーログインは"店舗仕入金額"
			apintKingakuKbn = 1
		Else
			'本部・ザー・SVRログインは"本部仕入金額"
			apintKingakuKbn = 0
		End If
	End If%>
<% If apintFcKbn = 3 Then %>
    <!-- 計出力内容(SVRﾛｸﾞｲﾝ時のみ) -->
      <tr>
		<td class="common_search_cell_header">計出力内容</td>
		<td class="cell_field">
			<input type="checkbox" value="1" id="chkSumKigyo" name="chkSumKigyo" <% If CInt(apintSumKigyo) = 1 Then %>checked <% End If %>>
				<label for="chkSumKigyo">企業計</label>
			<input type="checkbox" value="1" id="chkTotal" name="chkTotal" <% If CInt(apintTotal) = 1 Then %>checked <% End If %>>
				<label for="chkTotal">総合計</label>
		</td>
      </tr>
<% End If %>
	</table>
  </td></tr>
  <tr><td>
      <%'TODO:参照期間メッセージ表示【以降4行追加】（このコメントは削除します） %>
      <%If Trim(Session("ComType")) <> CON_ASPIT and apstrLimitMessage <> "" Then%>
            <!-- 参照期間メッセージ -->
            <span class="forMessage"><%cwStr(apstrLimitMessage)%></span>
      <%End If%>
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();asjChangeOutputPattern();" />
		</td></tr>
	</table>
  </td></tr>
  </table>
<%  '共通隠し項目作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: 共通隠し項目HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成  by 池松
'************************************************************************
%>
	<input type="hidden" name="hidTenpoKbn"   value="<% = apintKbn %>">
<!-- Cookie保存用検索項目 -->
	<input type="hidden" name="hidRdoSort"    value="<%=apintSort%>">
	<input type="hidden" name="hidRdoUriage"  value="<%=apintUriage%>">
	<input type="hidden" name="hidSelPage"    value="<%=apstrSelPage%>">
	<input type="hidden" name="hidRdoKikan"   value="<%=apintKikan%>">
	<input type="hidden" name="hidRdoJyoken"  value="<%=apintJyoken%>">
	<input type="hidden" name="hidRdoWeekDay" value="<%=apintWeekKikan%>">
	<input type="hidden" name="hidSelYF"      value="<%=apstrFromYear%>">
	<input type="hidden" name="hidSelMF"      value="<%=apstrFromMonth%>">
	<input type="hidden" name="hidSelDF"      value="<%=apstrFromDay%>">
	<input type="hidden" name="hidSelYT"      value="<%=apstrToYear%>">
	<input type="hidden" name="hidSelMT"      value="<%=apstrToMonth%>">
	<input type="hidden" name="hidSelDT"      value="<%=apstrToDay%>">
	<input type="hidden" name="hidSelKigyo"   value="<%=apstrKigyoInit%>">
	<input type="hidden" name="hidSelKigyoCd" value="<%=apstrKigyoCd%>">
	<input type="hidden" name="hidSelTenpoCd">
<% If apintFcKbn = 0 Then %>
	<input type="hidden" name="selKigyoList"  value="<%=aplngKigyoCd%>">
<% ElseIf apintFcKbn = 3 Then %>
	<input type="hidden" name="selKigyoList"  value="0">
<% End If 

   '店舗CDの設定(店舗ﾛｸﾞｲﾝ時以外は"0")
   If apintKbn = 1 Then %>
		<input type="hidden" name="hidSelTenpo" value="0">
<% Else %>
		<input type="hidden" name="hidSelTenpo" 
		       value="<%=cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
<% End If%>
	<input type="hidden" name="hidOutputPattern" value="<%=apintOutputPattern%>">
	<input type="hidden" name="hidKingakuKbn"    value="<%=apintKingakuKbn%>">
	<input type="hidden" name="hidChkSumKigyo"   value="<%=apintSumKigyo%>">
	<input type="hidden" name="hidChkTotal"    value="<%=apintTotal%>">
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
<%' カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">

<!-- 対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用 -->
	<!-- FROM初期値 -->
    <%'TODO:以下URIAGE_YEARRANGE_PREVに関するコメントアウトおよび処理の追加は「年」リスト表示のための処理（このコメントは削除します） %>
    <%'TODO:コメントアウトした処理は最終的に処理ごと削除すること！！！（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%=CInt(apstrSysNendo)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=CInt(apstrSysNendo) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=CInt(aplngLimitNendo)%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%=Left(apstrSysGatsudo, 4)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=CInt(Left(apstrSysGatsudo, 4)) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=CInt(aplngLimitGatsudoY)%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<%=Left(apstrSysDate, 4)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%=CInt(Left(apstrSysDate, 4)) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%=CInt(aplngLimitDateY)%>">
	<!-- TO初期値 -->
    <%'TODO:以下URIAGE_YEARRANGE_PREVに関するコメントアウトおよび処理の追加は「年」リスト表示のための処理（このコメントは削除します） %>
    <%'TODO:コメントアウトした処理は最終的に処理ごと削除すること！！！（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"     value="<%=CInt(apstrSysNendo)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Nendo_To"     value="<%=CInt(apstrSysNendo) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"     value="<%=CInt(aplngLimitNendo)%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To"   value="<%=Left(apstrSysGatsudo, 4)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<%=CInt(Left(apstrSysGatsudo, 4)) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<%=CInt(aplngLimitGatsudoY)%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_To"       value="<%=Left(apstrSysDate, 4)%>">
	<%'<input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<%=CInt(Left(apstrSysDate, 4)) - URIAGE_YEARRANGE_PREV%><%'">%>
    <%'TODO:以下1行追加（このコメントは削除します） %>
	<input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<%=CInt(aplngLimitDateY)%>">
	
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	
<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>

<%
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