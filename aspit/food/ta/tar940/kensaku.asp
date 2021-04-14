<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kesaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　  : Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*              : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*              : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t\selectbox_param\common.asp"-->	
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

' --- 検索条件 ---
Dim apstrNendo              '年度(ｾﾚｸﾄﾎﾞｯｸｽ範囲指定用)
Dim apstrTaisyoYear	        '対象期間(年)
Dim apstrTaisyoMonth		'対象期間(月)
Dim apintEstimateKind	    '予測期間(0:予測期間より / 1:売上日別)
Dim apintEstimateRange      '予測期間(0:月度 / 1:期間)
Dim apstrGetsudoY			'予測期間(月度時・年)
Dim apstrGetsudoM			'予測期間(月度時・月)
Dim apstrPastRange			'予測期間(過去xか月)
Dim apstrFromYear			'予測期間(FROM)年(期間)
Dim apstrFromMonth			'予測期間(FROM)月(期間)
Dim apstrFromDay			'予測期間(FROM)日(期間)
Dim apstrToYear				'予測期間(TO)年(期間)
Dim apstrToMonth			'予測期間(TO)月(期間)
Dim apstrToDay				'予測期間(TO)日(期間)
Dim aplngIncludeHolidaySale '(1:祝日の売上を予測期間に含める / 0:含めない)
Dim apstrKigyoInit          '企業選択初期値
Dim apstrTenpoInit			'店舗選択初期値
Dim apstrKigyoCd            '企業CD(明細表示店舗特定用)
Dim apstrTenpoCd			'店舗CD(明細表示店舗特定用)
Dim apintAmountFlg			'金額表示区分
Dim apintRptOutFlg			'帳票出力区分

'画面遷移用
Dim apstrSelKigyoCd			'遷移パラメータ - 企業CD
Dim apstrSelTenpoCd		    '遷移パラメータ - 店舗CD
Dim apstrSessID				'遷移パラメータ - セッションID
Dim apstrWkCreateDate		'遷移パラメータ - Wk作成日時
Dim apstrUriDate			'遷移パラメータ - 売上日

%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.3 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xCnt		'件数
	Dim xData()		'決算ﾃﾞｰﾀ
    Dim xNendoFlg	'年度フラグ
    Dim xGetudo     '月度
    Dim xTemp
    Dim xCol
    Dim xTo
    Dim xResultCode
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =     "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "asGetData(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        apintErrorCd = 1
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintErrorCd = SQL_NG
        Else            
            apintErrorCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
		
	'決算日を求める
	apstrKessanM = right("00" & clng(xData(0,0)),2)  '決算月
	apstrKessanD = right("00" & clng(xData(1,0)),2)  '決算日
	xNendoFlg = CLng(xData(2,0))				     '年度ﾌﾗｸﾞ
	apintGetudoFlg = CLng(xData(3,0))				 '月度ﾌﾗｸﾞ
	

	'月度を検索
	Call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,xGetudo)
	'基点日取得
	Call csGetGetudoDate(xGetudo,apstrKessanD,apintGetudoFlg,apstrKitenbi,xTo)
	'年度を取得
	apstrNendo = cfGetTaisyoNendo(xGetudo,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	If apintKbn = "1" Then
		'本部の場合=売上初期日付
		xCol = 4
	Else
		'店舗の場合=店舗売上初期日付
		xCol = 5
	End If
	
	If xData(xCol,0)="" Or isNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	apstrDefDay = Format(DateAdd("d",-1*CLng(xTemp),apstrSysDate),"yyyy/mm/dd")
	
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)

	afGetHiduke = True

End Function
%>

<%
Function afGetGenkaDisplayFlg()
'************************************************************************
'*  関数名　　: Function afGetGenkaDisplayFlg() 
'*  機能概要　: 原価表示区分の表示/非表示設定フラグ取得
'*  引数　　　: xDsipFlg : 0⇒非表示 / 1⇒表示
'*  備考　　　:
'*  更新履歴　: Rev 12.4.26 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql	'SQL文
Dim xCnt	'取得件数
Dim xArr()	'取得結果(配列)
Dim xResultCode
Dim xParameterList

	'初期化
	afGetGenkaDisplayFlg = False
	apstrGenkaDispFlg = 0 '非表示
	
    Set xParameterList = New ParameterList

	xSql =		  " SELECT COUNT(M_店舗.店舗CD) FROM M_店舗 "	
    xSql = xSql & "     INNER JOIN ( "
	xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintFcKbn, aplngKigyoCd, apstrLogonId,xParameterList)
	xSql = xSql & "     ) WK_店舗"
    xSql = xSql & " ON M_店舗.企業CD = WK_店舗.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = WK_店舗.店舗CD "
    xSql = xSql & " WHERE FC区分 = 1 "


	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetGenkaDisplayFlg(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        'データ取得成功
        If CLng(xArr(0, 0)) > 0 Then
            'データ取得件数が1件以上の場合、原価表示区分を表示する
            apstrGenkaDispFlg = 1
        End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintErrorCd = SQL_NG
        Else            
            apintErrorCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	
    Set xParameterList = Nothing

	'戻り値設定
	afGetGenkaDisplayFlg = True
End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*            : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*            : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xEstimateY	'予測期間(月度時・年)
Dim xEstimateM	'予測期間(月度時・月)

	'シフトからの戻りフラグが1の場合、検索条件保存Cookieより設定値を取得する
	If apBackFlg = "1" Then
		Dim xArr
		
		'画面遷移前(0), CookieCount(0)、遷移回数(0)、xArr(Cookie保存配列)
		Call cfGetCookieDdown(0,0,0,xArr)
		
		apstrTaisyoYear	   = xArr("selTaisyoYear") 
		apstrTaisyoMonth   = xArr("selTaisyoMonth") 
		apintEstimateKind  = xArr("rdoEstimateKind")
		apintEstimateRange = xArr("rdoEstimateRange")
		apstrGetsudoY      = xArr("selGetsudoY")
		apstrGetsudoM      = xArr("selGetsudoM")
		apstrPastRange	   = xArr("selPastRange")
		apstrFromYear      = xArr("selFromYear")
		apstrFromMonth     = xArr("selFromMonth")
		apstrFromDay       = xArr("selFromDay")
		apstrToYear        = xArr("selToYear")
		apstrToMonth       = xArr("selToMonth")
		apstrToDay         = xArr("selToDay")
        aplngIncludeHolidaySale = cfTryCLng(xArr("rdoIncludeHolidaySale"), 1)
		apintAmountFlg	   = xArr("rdoAmount")
		apintRptOutFlg	   = xArr("rdoRptOutput")
		aplngOutputType	   = xArr("rdoOutputType")
        aplngPersonalCostRateCalculateMethod = xArr("rdoPersonalCostRateCalculateMethod")
		
		apstrKigyoInit     = xArr("KigyoCd")			'選択企業CD
		apstrKigyoCd       = xArr("MeisaiselKigyo")		'抽出対象企業CD
		apstrTenpoInit     = xArr("TenpoCd")			'選択店舗CD
		apstrTenpoCd       = xArr("MeisaiselTenpo")		'抽出対象店舗CD
	End If
	 
	'対象期間(システム日付月度)
	Dim xTempArr
	xTempArr = split(apstrDefMonth, "/")
	xEstimateY = xTempArr(0)
	xEstimateM = xTempArr(1)

	'予測期間(対象期間の前月度)
	If CLng(xEstimateM) = 1 Then
		xEstimateY = CStr(CLng(xEstimateY) - 1)
		xEstimateM = "12"
	Else
		xEstimateY = xEstimateY
		xEstimateM = CStr(CLng(xEstimateM) - 1)
		xEstimateM = right("00" & xEstimateM, 2) '2桁0埋め
	End If
	
	
	'シフト入力からの戻り時のパラメータ設定
	apstrSelKigyoCd	= Request("selKigyo")
	apstrSelTenpoCd	= Request("selTenpo")
	apstrSessID = Request("sessID")
	apstrWkCreateDate = Request("wkCreateDate")	
	apstrUriDate = Request("selUriage")
	
	'設定値が空の場合、初期値を設定
	If apstrTaisyoYear = ""    Then apstrTaisyoYear = xTempArr(0)    End If '対象期間(年)
	If apstrTaisyoMonth = ""   Then apstrTaisyoMonth = xTempArr(1)   End If '対象期間(月)
	If apintEstimateKind = ""  Then apintEstimateKind= 0			 End If '予測期間(0:予測期間より / 1:売上日別)
	If apintEstimateRange = "" Then apintEstimateRange= 0			 End If '予測期間(0:月度 / 1:期間)
	If apstrGetsudoY = ""	   Then apstrGetsudoY = xEstimateY       End If '予測期間(月度時・年)
	If apstrGetsudoM = ""	   Then apstrGetsudoM = xEstimateM	     End If '予測期間(月度時・月)
	If apstrPastRange = ""	   Then apstrPastRange = "3"			 End If '予測期間(過去xか月)
	If aplngIncludeHolidaySale = "" Then aplngIncludeHolidaySale = 1 End if '(1:祝日の売上を予測期間に含める / 0:含めない)
    If apintAmountFlg = ""	   Then apintAmountFlg = 0				 End If	'金額表示区分
	If apintRptOutFlg = ""	   Then apintRptOutFlg = 0				 End If	'帳票出力区分
    If aplngOutputType = ""    Then aplngOutputType = 0              End If '出力形式
    If aplngPersonalCostRateCalculateMethod = "" Then aplngPersonalCostRateCalculateMethod = 0 End If '総人件費率計算方法
	
	If apBackFlg = ""		   Then apBackFlg = 0		    		 End If 'シフトからの戻りフラグ
	If apstrSelKigyoCd = ""    Then apstrSelKigyoCd = apstrKigyoCd   End If 'シフトからの戻り遷移時パラメータ(企業CD)
	If apstrSelTenpoCd = ""    Then apstrSelTenpoCd = apstrTenpoCd   End If 'シフトからの戻り遷移時パラメータ(店舗CD)
	If apstrSessID = ""		   Then apstrSessID = Session.SessionID  End If 'シフトからの戻り遷移時パラメータ(セッションID)
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*            : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*            : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xIdx
Dim xSelected			'ｾﾚｸﾄﾎﾞｯｸｽ表示時文言
Dim xKigyoTitle		    '企業ｾﾚｸﾄﾀｲﾄﾙ
Dim xintYearRangeFrom	'対象期間ｾﾚｸﾄ値(FROM)
Dim xintYearRangeTo		'対象期間ｾﾚｸﾄ値(TO)

Dim xDivGatsudoDisp		'予測期間(月度)表示スタイル
Dim xDivKikanDisp		'予測期間(期間)表示スタイル
		
		
	xKigyoTitle = "企業名"
	If apintFcKbn = 1 Then
		'ｼﾞｰﾛｸﾞｲﾝ時、「企業名(R)」を表示
		xKigyoTitle = xKigyoTitle & "(R)"
	End If
	
	'対象期間範囲設定
	xintYearRangeFrom = CLng(left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = CLng(left(apstrSysDate,4)) + 1
	
	'検索条件を設定
	Call asSetSearchItem()
	
	'予測期間の表示スタイル設定
	xDivGatsudoDisp = ""
	xDivKikanDisp = "display:none"
	
	If apintEstimateRange = 1 Then
		'予測期間 = 期間
		xDivGatsudoDisp = "display:none"
		xDivKikanDisp = ""
	End If
%>
<!--HTML本文開始-->
  <form name="frmKensaku" id="idFrmKensaku" action="../<%cwStr(apstrPGID)%>/default.asp" target="_self"
		method="POST" onsubmit="return false">
  <!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
    <table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<!-- 対象期間 -->
	  <tr>
	    <td style="width:130px;" class="common_search_cell_header">対象期間</td>
		<td class="cell_field">
			<% '管理者ログインの場合はテキスト表示 %>
			<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
				<input type="text" name="selTaisyo_Year" id="idTaisyo_Year" class="txtNum4"
			           maxlength="4" value="<%cwStr(apstrTaisyoYear)%>">
			<%Else%>
				<select size="1" name="selTaisyo_Year" id="idTaisyo_Year" style="HEIGHT: 20px;">
					<% For xIdx = xintYearRangeFrom To xintYearRangeTo 
					       xSelected = ""
					       If CStr(xIdx) = apstrTaisyoYear Then xSelected = "selected" %>
					   <option value="<%cwStr(xIdx)%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<% Next %>	
				</select>
			<%End If%>
			<label>年</label>
			<select size="1" name="selTaisyo_Month" id="idTaisyo_Month" style="HEIGHT: 20px;">
				<% For xIdx = 1 To 12 
				       xSelected = "" 
				       If right("00" & xIdx,2) = apstrTaisyoMonth Then xSelected = "selected" %>
				   <option value="<%cwStr(right("00" & xIdx,2))%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
				<% Next %>
			</select>
			<label>月度</label>
		</td>
	  </tr>
	<!-- 予測期間 -->
	  <tr>
	    <td class="common_search_cell_header" rowspan="5">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'TAR940_Yosoku_Kikan')">予測期間</span>
        </td>
	  </tr>
	  <tr>
		<td class="cell_field">
		    <div id="divRdoEstimateKind">
				<input type="radio" value="0" name="rdoEstimateKind" 
					   id="rdoEstimateKind_0" <% If apintEstimateKind = 0 Then %> checked <% end if %>
					   onclick="asjSetItemForEstimateKind(0);">
					<label for="rdoEstimateKind_0">予測期間より予測</label>
				<input type="radio" value="1" name="rdoEstimateKind" 
					   id="rdoEstimateKind_1" <% If apintEstimateKind = 1 Then %> checked <% end if %>
					   onclick="asjSetItemForEstimateKind(1);">
					<label for="rdoEstimateKind_1">日別売上予測入力</label>
			</div>
		</td>
	  </tr>
	  <tr>
		<td class="cell_field">
			<div id="divRdoEstimateRange">
				<input type="radio" value="0" name="rdoEstimateRange" 
					   id="rdoEstimateRange_0" <% If apintEstimateRange = 0 Then %> checked <% end if %>
					   onclick="asjSetItemForEstimateRange(0);">
				    <label for="rdoEstimateRange_0">月度</label>
				<input type="radio" value="1" name="rdoEstimateRange" 
				       id="rdoEstimateRange_1" <% If apintEstimateRange = 1 Then %> checked <% end if %>
				       onclick="asjSetItemForEstimateRange(1);">
				    <label for="rdoEstimateRange_1">期間</label>
			</div>
		</td>
	  </tr>
	  <tr>
		<td class="cell_field">
			<div id="divGetsudo" style="<%cwStr(xDivGatsudoDisp)%>">
				<select size="1" name="selGetsudoY" id="selGetsudoY" style="HEIGHT: 20px;">
					<%  For xIdx = xintYearRangeFrom To xintYearRangeTo
							xSelected = "" 
							If CStr(xIdx) = apstrGetsudoY Then xSelected = "selected" %>
						<option value="<%cwStr(xIdx)%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<select size="1" name="selGetsudoM" id="selGetsudoM" style="HEIGHT: 20px;">
					<%	For xIdx = 1 To 12
						    xSelected = "" 
							If right("00" & xIdx,2) = apstrGetsudoM Then xSelected = "selected" %>
						<option value="<%cwStr(right("00" & xIdx,2)) %>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<%	Next %>
				</select>
				<label>月度を含む過去</label>
				<select size="1" name="selPastRange" id="selPastRange" class="selNum1">
	                <%	For xIdx = 1 To 6 %>
		                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apstrPastRange, xIdx)) %>>
                            <% cwStr(xIdx) %>
		                </option>
	                <%	Next %>
                </select>
				<label>ヶ月</label>
			</div>
			
			<!-- 予測期間="期間"時  -->
			<div id="divKikan" style="<%cwStr(xDivKikanDisp)%>">
				<%'▽▽▽ From年 ▽▽▽ %>
				<select size="1" name="selFromYear" id="idFromYear" style="HEIGHT: 20px;" onchange="cfGetYoubi_From();">
					<option value=""></option>
					<%  For xIdx = xintYearRangeFrom To xintYearRangeTo
							xSelected = "" 
							If CStr(xIdx) = apstrFromYear Then xSelected = "selected" %>
						<option value="<%cwStr(xIdx)%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<%'▽▽▽ From月 ▽▽▽%>
				<select id="idFromMonth" name="selFromMonth" onchange="cfGetYoubi_From();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrFromMonth Then xSelected = "selected" %>
					   <option value="<%cwStr(Right("0" & xIdx, 2))%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ From日 ▽▽▽%>
					<select id="idFromDay" name="selFromDay" onchange="cfGetYoubi_From();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrFromDay Then xSelected = "selected" %>
						   <option value="<%cwStr(Right("0" & xIdx, 2))%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
						<% Next%>
					</select>日
					<span id="idFromYoubi"></span>&nbsp;
					<%'カレンダー%>
					<img id="idCalenderFrom1" src="<%cwStr(G_CON_IMG_CALENDER)%>" class="point imgCalender" alt="カレンダーを表示します" 
						 onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '予測期間From', '', cfGetYoubi_From, <%cwStr(xintYearRangeFrom)%>, <%cwStr(xintYearRangeTo)%>, 10, 100);">
					<img id="idCalenderFrom2" src="<%cwStr(G_CON_IMG_CALENDER_DIS)%>" class="imgCalender" style="display:none">
				～
				<%'▽▽▽ To年 ▽▽▽%>
				<select size="1" name="selToYear" id="idToYear" style="HEIGHT: 20px;" onchange="cfGetYoubi_To();">
					<option value=""></option>
					<%  For xIdx = xintYearRangeFrom To xintYearRangeTo
							xSelected = "" 
							If CStr(xIdx) = apstrToYear Then xSelected = "selected" %>
						<option value="<%cwStr(xIdx)%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<%'▽▽▽ To月 ▽▽▽%>
				<select id="idToMonth" name="selToMonth" onchange="cfGetYoubi_To();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrToMonth Then xSelected = "selected" %>
					   <option value="<%cwStr(Right("0" & xIdx, 2))%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ To日 ▽▽▽%>
					<select id="idToDay" name="selToDay" onchange="cfGetYoubi_To();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrToDay Then xSelected = "selected" %>
						   <option value="<%cwStr(Right("0" & xIdx, 2))%>" <%cwStr(xSelected)%>><%cwStr(xIdx)%></option>
						<% Next%>
					</select>日
					<span id="idToYoubi"></span>&nbsp;
				<%'カレンダー%>
				<img id="idCalenderTo1" src="<%cwStr(G_CON_IMG_CALENDER)%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '予測期間To', '', cfGetYoubi_To, <%cwStr(xintYearRangeFrom)%>, <%cwStr(xintYearRangeTo)%>, 10, 100);">
				<img id="idCalenderTo2" src="<%cwStr(G_CON_IMG_CALENDER_DIS)%>" class="imgCalender" style="display:none">
			</div>
		</td>
	  </tr>
        <!-- 祝日の売上を予測期間に含める／含めない -->
      <tr>
          
          <td class="cell_field">
              <div id="divIncludeHolidaySale">
                  <input type="radio" value="1" name="rdoIncludeHolidaySale" 
			             id="rdoIncludeHolidaySale_1" <% cwStr(cfCompareToChecked(aplngIncludeHolidaySale, 1)) %>>
		          <label for="rdoIncludeHolidaySale_1">祝日の売上を予測期間に含める</label>
		          <input type="radio" value="0" name="rdoIncludeHolidaySale" 
		                 id="rdoIncludeHolidaySale_0" <% cwStr(cfCompareToChecked(aplngIncludeHolidaySale, 0)) %>>
		          <label for="rdoIncludeHolidaySale_0">祝日の売上を予測期間に含めない</label>
              </div>
          </td>
      </tr>
<% If apintFcKbn = 1 Then %>
    <!-- 企業名(ｼﾞ-ﾛｸﾞｲﾝ時のみ) -->
      <tr>
		<td class="common_search_cell_header"><%cwStr(xKigyoTitle)%></td>
		<td class="cell_field">
		  <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%cwStr(apstrKigyoInit)%>">
	      <select id="idKigyoSelector" name='selKigyoList' class='sel_100per' style="display:none;"></select>
          <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
		</td>
      </tr>
<% ElseIf apintFcKbn = 0 Then %>
	<!-- 本部ログイン・店舗ログイン時：ログイン企業CD -->
	<input type="hidden" name="selKigyoList" value="<%cwStr(aplngKigyoCd)%>">
<% ElseIf apintFcKbn = G_CON_FC_MODE_SVR Then %>
	<!-- SVRログイン時：0 -->
	<input type="hidden" name="selKigyoList" value="0">
<% End If %>

	<!-- 店舗名 -->
	<%'本部ログイン時のみ表示 %>
	<% If apintKbn = 1 Then %>
	  <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener" style="height:100px;">店舗名
		  <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle; width:40px; height:20px;">
		</td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%cwStr(apstrTenpoInit)%>">
	        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' 
			        multiple size='5' style="display:none;"></select>
            <input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
		</td>
	  </tr>
	<% Else %>
	  <input type="hidden" name="selTenpoList" 
		     value="<%cwStr(cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True))%>">  
	<% End If %>
	<!-- 原価金額表示区分 -->
	<%'本部・SVRログイン時のみ表示(ジーログイン時も表示しない) %>
	<% If (apintKbn = 1 and apintFcKbn = G_CON_FC_MODE_NORMAL) Or apintFcKbn = G_CON_FC_MODE_SVR Then
	       '原価表示区分表示フラグ=1の場合、原価表示区分を表示
		   If apstrGenkaDispFlg = 1 Then %>
		     <tr>
			   <td class="common_search_cell_header">原価金額表示区分</td>
			   <td class="cell_field">
			  	 <input type="radio" value="0" name="rdoAmount" 
			  		    id="rdoAmount_0" <% If apintAmountFlg = 0 Then %> checked <% end if %>>
			  	   <label for="rdoAmount_0">本部仕入金額</label>
			  	 <input type="radio" value="1" name="rdoAmount" 
			  		    id="rdoAmount_1" <% If apintAmountFlg = 1 Then %> checked <% end if %>>
			  	   <label for="rdoAmount_1">店舗仕入金額</label>
			   </td>
		     </tr>
	<%	   Else %>
			 <% '原価表示区分非表示の場合、本部仕入金額固定 %>
			 <input type="hidden" name="rdoAmount" value="0">  
	<%	   End if %>
	<% Else %>
	  <% '店舗・ジーログイン時は、店舗仕入金額固定 %>
	  <input type="hidden" name="rdoAmount" value="1">  
	<% End If %>
	<!-- 帳票出力区分 -->
	<tr>
	  <td class="common_search_cell_header">帳票出力区分</td>
	  <td class="cell_field">
	  	<input type="radio" value="0" name="rdoRptOutput" 
	  		   id="rdoRptOutput_0" <% If apintRptOutFlg = 0 Then %> checked <% end if %>>
	  		<label for="rdoRptOutput_0">総人件費を表示</label>
	  	<input type="radio" value="1" name="rdoRptOutput" 
	  		   id="rdoRptOutput_1" <% If apintRptOutFlg = 1 Then %> checked <% end if %>>
	  		<label for="rdoRptOutput_1">PA人件費を表示</label>
	  </td>
	</tr>
	<!-- 出力形式 -->
          <tr>
            <td class="common_search_cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_OutputType')" >出力形式</span>
            </td>
            <td class="cell_field" colspan="3">
                <div id="idOutputType" class="left">

                    <label for="lngOutputType_<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY) %>">
                        <input type="radio" name="lngOutputType"
                            id="lngOutputType_<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY) %>"
                            value="<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY) %>"
                            <% cwStr(cfCompareToChecked(aplngOutputType, P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY)) %>
                            />労働時間着地予測項目を表示しない
                    </label>
                    <label for="lngOutputType_<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY) %>">
                        <input type="radio" name="lngOutputType"
                            id="lngOutputType_<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY) %>"
                            value="<% cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY) %>"
                            <% cwStr(cfCompareToChecked(aplngOutputType, P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY)) %>
                            />労働時間着地予測項目を表示する
                    </label>
                </div>
            </td>
          </tr>
	<!-- 総人件費率計算方法 -->
          <tr>
            <td class="common_search_cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_PersonalCostRateCalculateMethod')" >総人件費率計算方法</span>
            </td>
            <td class="cell_field" colspan="3">
                <div id="idPersonalCostRateCalculateMethod" class="left">

                    <label for="lngPersonalCostRateCalculateMethod_<% cwStr(P_CON_TOTAL_PERSONAL_COST) %>">
                        <input type="radio" name="lngPersonalCostRateCalculateMethod"
                            id="lngPersonalCostRateCalculateMethod_<% cwStr(P_CON_TOTAL_PERSONAL_COST) %>"
                            value="<% cwStr(P_CON_TOTAL_PERSONAL_COST) %>"
                            <% cwStr(cfCompareToChecked(aplngPersonalCostRateCalculateMethod, P_CON_TOTAL_PERSONAL_COST)) %>
                            />総人件費
                    </label>
                    <label for="lngPersonalCostRateCalculateMethod_<% cwStr(P_CON_PERSONAL_COST_YOSAN) %>">
                        <input type="radio" name="lngPersonalCostRateCalculateMethod"
                            id="lngPersonalCostRateCalculateMethod_<% cwStr(P_CON_PERSONAL_COST_YOSAN) %>"
                            value="<% cwStr(P_CON_PERSONAL_COST_YOSAN) %>"
                            <% cwStr(cfCompareToChecked(aplngPersonalCostRateCalculateMethod, P_CON_PERSONAL_COST_YOSAN)) %>
                            />人件費予算
                    </label>
                </div>
            </td>
          </tr>
	  </table>
    </td></tr>
  <tr><td>

<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	  <table align="right">
		<tr><td>
		  <img src="<%cwStr(G_CON_IMG_BTN_SUB_RESET)%>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		       onclick="frmKensaku.reset();asjLoadCookie();" />
		</td></tr>
	  </table>
    </td></tr>
  </table>
<%  '隠し項目作成
	Call asMakeCommonHiddenHTML() %>
</form>

<!-- ページ遷移用FORM -->
  <form action="<%cwStr(LCase("../../te/tef06" & apintFcKbn & "/default.asp"))%>" method="post" id="idFrmPageMove" name="frmPageMove">
  <!--<form action="<%cwStr(LCase("../../ta/tar940/test.asp"))%>" method="post" id="idFrmPageMove" name="frmPageMove">-->
      <input type="hidden" name="hidPageMove">								<%'ページ遷移処理判定用フラグ%>
      <input type="hidden" name="selKigyo">									<%'処理対象企業CD %>
	  <input type="hidden" name="selTenpo">									<%'処理対象店舗CD %>
	  <input type="hidden" name="selUriage">							    <%'売上日(YYYY/MM/DD形式)CD %>
	  <input type="hidden" name="sessID" value="<%cwStr(Session.SessionID)%>">	<%'SESSIONID %>
	  <input type="hidden" name="wkCreateDate">								<%'Wk作成日時 %>
	　<input type="hidden" name="hidStartMode" value="<%cwStr(Request("hidStartMode"))%>">
  </form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: 隠し項目HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*            : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
%>
	<input type="hidden" name="hidTenpoKbn" value="<%cwStr(apintKbn)%>">
<!-- Cookie保存用検索項目 -->
	<input type="hidden" name="hidSelTaisyoYear"    value="<%cwStr(apstrTaisyoYear)%>">
	<input type="hidden" name="hidSelTaisyoMonth"   value="<%cwStr(apstrTaisyoMonth)%>">
	<input type="hidden" name="hidRdoEstimateKind"  value="<%cwStr(apintEstimateKind)%>">
	<input type="hidden" name="hidRdoEstimateRange" value="<%cwStr(apintEstimateRange)%>">
	<input type="hidden" name="hidSelGetsudoY"      value="<%cwStr(apstrGetsudoY)%>">
	<input type="hidden" name="hidSelGetsudoM"      value="<%cwStr(apstrGetsudoM)%>">
	<input type="hidden" name="hidSelPastRange"     value="<%cwStr(apstrPastRange)%>">
	<input type="hidden" name="hidSelYF"			value="<%cwStr(apstrFromYear)%>">
	<input type="hidden" name="hidSelMF" 			value="<%cwStr(apstrFromMonth)%>">
	<input type="hidden" name="hidSelDF"			value="<%cwStr(apstrFromDay)%>">
	<input type="hidden" name="hidSelYT"			value="<%cwStr(apstrToYear)%>">
	<input type="hidden" name="hidSelMT"			value="<%cwStr(apstrToMonth)%>">
	<input type="hidden" name="hidSelDT"			value="<%cwStr(apstrToDay)%>">
    <input type="hidden" name="hidRdoIncludeHolidaySale" value="<%cwStr(aplngIncludeHolidaySale)%>">
	<input type="hidden" name="hidRdoAmount"	    value="<%cwStr(apintAmountFlg)%>">
	<input type="hidden" name="hidRdoRptOutput"	    value="<%cwStr(apintRptOutFlg)%>">
	<input type="hidden" name="hidSelKigyo"			value="<%cwStr(apstrSelKigyoCd)%>">
	<input type="hidden" name="hidSelMeisaiKigyo"	value="<%cwStr(apstrSelKigyoCd)%>">
	<input type="hidden" name="hidSelMeisaiTenpo"   value="<%cwStr(apstrSelTenpoCd)%>">
	<input type="hidden" name="hidRdoOutputType"    value="<%cwStr(aplngOutputType)%>">
    <input type="hidden" name="hidRdoPersonalCostRateCalculateMethod" value="<%cwStr(aplngPersonalCostRateCalculateMethod)%>">
	
<!--再計算処理用隠し項目 -->
	<input type="hidden" name="hidUriageDate"       value="<%cwStr(apstrUriDate)%>">
	<input type="hidden" name="hidSessID"           value="<%cwStr(apstrSessID)%>">
	<input type="hidden" name="hidBackSeniFlg"      value="<%cwStr(apBackFlg)%>">
	<input type="hidden" name="hidWkCreateDate" id="idWkCreateDate" value="<%cwStr(apstrWkCreateDate)%>">
	<input type="hidden" name="hidFlgReCalc">
	
<% '店舗CDの設定(店舗ﾛｸﾞｲﾝ時以外は"0")
   If apintKbn = 1 Then %>
		<input type="hidden" name="hidSelTenpo" value="0">
<% Else %>
		<input type="hidden" name="hidSelTenpo" 
		       value="<%cwStr(cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True))%>">
<% End If%>
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"          name="Select_Common_KitenDay"         value ="<%cwStr(apstrKiten)%>">
	<input type="hidden" id="idSelect_Common_Mode"              name="Select_Common_Mode"             value ="<%cwStr(apintFcKbn)%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"      name="Select_Common_LogonKigyoCd"     value ="<%cwStr(aplngKigyoCd)%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"       name="Select_Common_LogonUserId"      value ="<%cwStr(apstrLogonId)%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"        name="Select_Common_TenpoKubun"       value ="0">
	<input type="hidden" id="idSelect_Common_FormId"            name="Select_Common_FormId"           value ="idFrmKensaku">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<!--javascript関数DelayExecute用隠し項目 -->
	<input type="hidden" id="hidDelayExecuteFunctionName" value="">
	<input type="hidden" id="hidDelayExecuteID" value="">
	
<%  'セッションチェック用hidden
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
'*  更新履歴　: Rev 12.4.3 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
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
	case 4 
		'CSVダウンロード失敗時
		xMsg = ""
    case G_CON_RESULT_CODE_NG
		'「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。」
		xMsg = MSG_ERR057
	case else
		'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
		xMsg = MSG_ERR001
	end select
%>
<!-- ｴﾗｰHTMLﾒｯｾｰｼﾞ表示 -->
<div id="divError" style="width:100%; height: auto !important;">
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="50px">
		<tr valign="center">
			<td nowrap align="center">
				<span class="forMessage"><% = xMsg %></span>
			</td>
		</tr>
	</table>
</div>
<% 
End Sub 
%>