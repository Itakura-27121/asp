<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : 2011/06/02 Rev 11.6.2 新規作成  by 佐藤
'*                  : 2013/01/22 Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*                  : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apstrBaseDate				'月度開始日

Dim apintKbn					'店舗区分（0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR）
Dim apstrGetudo					'月度

'gar050
Dim apstrKitenbi		'基点日
Dim apstrDefYear		'初期表示年度
Dim apstrDefMonth		'初期表示年月度
Dim apstrDefDay			'初期表示年月日
Dim apstrSysYear        'ｼｽﾃﾑ日付年度
Dim apstrSysMonth       'ｼｽﾃﾑ日付年月度
Dim apstrSysDate		'ｼｽﾃﾑ日付年月日

'画面遷移用変数
Dim apstrBackURL                '自画面URL

Dim apstrKikan					'対象期間(年度/月度/日)
Dim apstrShitei					'対象期間(単日/範囲)
Dim apstrWeekDayJyoken			'対象期間(同日/同曜日)

Dim apstrSelNenF				'対象期間(FROM)年(年度)
Dim apstrSelNenT				'対象期間(TO  )年(年度)

Dim apstrSelGetuYF				'対象期間(FROM)年(月度)
Dim apstrSelGetuMF				'対象期間(FROM)月(月度)
Dim apstrSelGetuYT				'対象期間(TO  )年(月度)
Dim apstrSelGetuMT				'対象期間(TO  )月(月度)

Dim apstrSelYF					'対象期間(FROM)年(日)
Dim apstrSelMF					'対象期間(FROM)月(日)
Dim apstrSelDF					'対象期間(FROM)日(日)
Dim apstrSelYT					'対象期間(TO  )年(日)
Dim apstrSelMT					'対象期間(TO  )月(日)
Dim apstrSelDT					'対象期間(TO  )日(日)

Dim apstrUriage					'売上条件(純売上(税込)/純売上(税抜)/総売上(税込)/総売上(税抜))
Dim apstrSort					'表示区分(業態別/地区別/店舗別/直営FC別)
Dim apstrSequence				'表示順(店舗順/金額順/客数順/客単価順)
Dim apstrRuikei					'累計表示(有/無)
Dim apstrKizon					'既存店合計(不要/店舗単位除外/日付単位除外)
Dim apstrFormat					'出力ﾌｫｰﾏｯﾄ(No.1/No.2/No.3)
Dim apstrFormatFlg				'売上データ

Dim apstrTenpo					'検索部店舗CD
Dim apstrKigyo                  '検索部企業CD

Dim apintKensakuFlg				'検索ﾌﾗｸﾞ

Dim apblnFCTenpoExistFlg        'FC店有無判定ﾌﾗｸﾞ

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrBackFlg
Dim apstrSeniMotoURL


%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
	
	'HTML作成

	call asKensakuMakeHTML

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo	
	
	'SVRﾕｰｻﾞは店舗ｺｰﾄﾞは「本部」
	if apintFcKbn = 3 then
		apintKbn = 1
	else
		'店舗ｺｰﾄﾞが本部か店舗か判断	
		xSql = "SELECT 店舗区分 FROM M_店舗" & _
				   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aplngKigyoCd 
 
		Select Case cfGetSearchData(xSql,apintKbn,false)
		case SQL_NG
		'ｴﾗｰ
			apintErrFlg = SQL_NG
			call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrFlg = 2
			exit function
		case SQL_SUCCESS
		end select
	end if
	
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	

	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	If apintKbn = "1" Then
		xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	Else
		xSql = xSql & "     , ISNULL(M_企業修正.店舗売上初期日付, 0)"
	End If
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)
		Case SQL_NG
			'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
			Exit Function
	End Select	

	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(apstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), apstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'システム日付の年度・月度を取得
	Call csGetGetudo(apstrSysDate, xstrKessanD, xintGetudoFlg, apstrSysMonth)
	apstrSysYear = cfGetTaisyoNendo(apstrSysMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	afGetHiduke = true

End function
%>

<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.16 新規作成 by 佐藤
'*              : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*              : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
Dim xKigyoNm

'画面遷移用
Dim xArr
Dim xBackFlg    '戻り判定ﾌﾗｸﾞ
Dim xBackURL    '戻りURL
	
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		
		'cookieより値取得
		Call cfGetCookieDdown(apstrBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")			'遷移元URL設定
		apstrKikan  = xArr("rdoDateJyoken")		'年/月/日
		apstrShitei = xArr("rdoDateKikan")		'単日/範囲
		apstrWeekDayJyoken = xArr("rdoDayWeek")	'同日/同曜日

		'対象期間
		apstrSelNenF = xArr("selFromYear")
		apstrSelGetuYF  = xArr("selFromYear")
		apstrSelGetuMF  = xArr("selFromMonth")
		apstrSelYF  = xArr("selFromYear")
		apstrSelMF  = xArr("selFromMonth")
		apstrSelDF  = xArr("selFromDay")
	
		'設定値がセレクトボックス範囲外の場合は初期値を設定する
		If CInt(apstrSelNenF) > CInt(apstrSysYear) Or CInt(apstrSelNenF) < CInt(apstrSysYear) - URIAGE_YEARRANGE_PREV Then
			apstrSelNenF   = apstrDefYear
		End If
		If CInt(apstrSelGetuYF) > CInt(left(apstrSysMonth,4)) Or CInt(apstrSelGetuYF) < CInt(left(apstrSysMonth,4)) - URIAGE_YEARRANGE_PREV Then
			apstrSelGetuYF = Left(apstrDefMonth, 4)
			apstrSelGetuMF = Right(apstrDefMonth, 2)
		End If
	
		If apstrShitei = "2" Then
			apstrSelNenT  = xArr("selToYear")
			apstrSelGetuYT  = xArr("selToYear")
			apstrSelGetuMT  = xArr("selToMonth")
			apstrSelYT  = xArr("selToYear")
			apstrSelMT  = xArr("selToMonth")
			apstrSelDT  = xArr("selToDay")
			
			'設定値がセレクトボックス範囲外の場合は初期値を設定する
			If CInt(apstrSelNenT) > CInt(apstrSysYear) Or CInt(apstrSelNenT) < CInt(apstrSysYear) - URIAGE_YEARRANGE_PREV Then
				apstrSelNenT   = apstrDefYear
			End If
			If CInt(apstrSelGetuYT) > CInt(left(apstrSysMonth,4)) Or CInt(apstrSelGetuYT) < CInt(left(apstrSysMonth,4)) - URIAGE_YEARRANGE_PREV Then
				apstrSelGetuYT = Left(apstrDefMonth, 4)
				apstrSelGetuMT = Right(apstrDefMonth, 2)
			End If
		End If
				
		apstrUriage = xArr("rdoUriage")			'売上条件
		apstrSort = xArr("rdoSort_uri")			'表示区分
		apstrSequence = xArr("rdoSequence")		'表示順
		apstrRuikei = xArr("rdoRuikei")			'累計表示
		apstrKizon = xArr("rdoKizon")			'既存店合計
		apstrFormat = xArr("rdoFormat")			'出力フォーマット
		apstrFormatFlg = xArr("chkFormat")      '売上データチェック
		apstrTenpo = xArr("TenpoCd")			'検索部店舗CD
		apstrKigyo = xArr("KigyoCd")			'検索部企業CD
		
		'検索フラグ取得
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
	end if
	
	'項目初期値設定
	
	If apstrKikan = ""	   Then apstrKikan = 3 End If
	If apstrShitei = ""    Then apstrShitei = 2 End If
	If apstrWeekDayJyoken = "" Then apstrWeekDayJyoken = 1 End If
	If apstrUriage = ""    Then apstrUriage = 1 End If
	If apstrSort = ""      Then apstrSort = 1   End If
	If apstrSequence = ""  Then apstrSequence = 1 End If
	If apstrRuikei = ""    Then apstrRuikei = 1 End If
	If apstrKizon = ""     Then apstrKizon = 0 End If
	If apstrFormat = ""    Then apstrFormat = 0 End If
	If apstrFormatFlg = "" Then apstrFormatFlg = 1 End If
	If apstrTenpo = ""     Then apstrTenpo = "0" End If 
	If apstrKigyo = ""     Then apstrKigyo = "0" End If
		
	'対象期間日付初期値設定
	If apstrSelNenF = ""   Then apstrSelNenF = apstrDefYear End If
	If apstrSelNenT = ""   Then apstrSelNenT = apstrDefYear   End If
	If apstrSelGetuYF = "" Then apstrSelGetuYF = Left(apstrDefMonth, 4) End If
	If apstrSelGetuMF = "" Then apstrSelGetuMF = Right(apstrDefMonth, 2) End If
	If apstrSelGetuYT = "" Then apstrSelGetuYT = Left(apstrDefMonth, 4) End If
	If apstrSelGetuMT = "" Then apstrSelGetuMT = Right(apstrDefMonth, 2) End If
	If apstrSelYF = ""     Then apstrSelYF = Left(apstrDefDay, 4) End If
	If apstrSelMF = ""	   Then apstrSelMF = Mid(apstrDefDay, 6, 2) End If
	If apstrSelDF = ""     Then apstrSelDF = Right(apstrDefDay, 2) End If
	If apstrSelYT = ""     Then apstrSelYT = Left(apstrDefDay, 4) End If
	If apstrSelMT = ""     Then apstrSelMT = Mid(apstrDefDay, 6, 2) End If
	If apstrSelDT = ""     Then apstrSelDT = Right(apstrDefDay, 2) End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)		
		
%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<colgroup>
		<col width="105px" />
		<col width="355px" />
		<col width="75px" />
		<col width="350px" />
	</colgroup>
		<!-- 対象期間 -->	    
		<tr>
			<td class="common_search_cell_header" rowspan="5">対象期間</td>
			<td class="cell_field cell_select_field">
				<%
				'条件選択ラジオボタン
				'	引数1 : 初期選択値(1:年度 2:月度 3:日)
				%>
				<%	if apstrKikan = "" then
						Call csDateJyokenHtml(3) 
					else
						Call csDateJyokenHtml(cint(apstrKikan)) 
					end if
				%>
			</td>
			
		<% if (apintKbn = "1") then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
			<% if (apintFcKbn = 0) or (apintFcKbn = 3) then %>
				<td rowspan="12"  class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
				  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td rowspan="12" class="cell_field cell_select_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="23" style="display:none;" multiple>
					</select>
					<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpo%>">
					<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
					<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
					<% if (apintFcKbn = 0) then '本部・店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業CD %>	
						<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
					<% Else 'SVRログイン時は企業CDは0 %>	
						<input type="hidden" name="selKigyoList" value="0">
					<% End If %>	
				</td>	
			<% else %>
				<% if apintFcKbn = 1 then	
					'FCｻﾞｰ
						xKigyoNm = "企業名(R)"
					elseIf apintFcKbn = 2 then	
					'FCｼﾞｰ
						xKigyoNm = "企業名(E)"
					end if
				 %>		 		
				<!-- 企業名 -->
				<td class='common_search_cell_header' height="30px" nowrap><% = xKigyoNm %></td>
				<td class='cell_field' height="30px">
					<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" style="display:none;"></select>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrKigyo%>">
				</td>	
			<% end if %>
			</td>
		<% end if %>
		</tr>
		<tr>
			<td class="cell_field cell_select_field">
				<%
				'曜日条件選択ラジオボタン
				'	引数1 : 初期選択値(1:同日 2:同曜日)
				%>
				<%	if apstrWeekDayJyoken = "" then
						Call csWeekDayJyokenHtml(1)
					else
						Call csWeekDayJyokenHtml(cint(apstrWeekDayJyoken))
					end if
				%>
			</td>
			<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
				<!-- 店舗名 -->
				<td rowspan="10" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
					店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td rowspan="10" class="cell_field cell_select_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="21" style="display:none;" multiple>
					</select>
					<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpo%>">
					<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
					<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
				</td>	
			<% end if %>
		</tr>
		<tr>

			<td class="cell_field cell_select_field">
				<%
				'期間選択ラジオボタン
				'	引数1 : 初期選択値(1:単日指定 2:範囲指定)
				%>
				<%	if apstrShitei = "" then
						Call csDateKikanHtml(2)
					else
						Call csDateKikanHtml(cint(apstrShitei))
					end if
				%>
			</td>			
			
		</tr>		
			
		<tr>
			<td class="cell_field cell_select_field">
				<%
				'期間Fromセレクトボックス
				%>
				<% Call csDateFromHtml(apstrSelNenF, _
									   apstrSelGetuYF, apstrSelGetuMF, _
									   apstrSelYF, apstrSelMF, apstrSelDF, _
									   cint(Left(apstrSysDate,4)), cint(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 200, 100, "対象From")%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<% = CInt(apstrSysYear) %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<% = CInt(apstrSysYear) - URIAGE_YEARRANGE_PREV%>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<% = CInt(left(apstrSysMonth,4)) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<% = CInt(left(apstrSysMonth,4)) - URIAGE_YEARRANGE_PREV%>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<% = CInt(Left(apstrSysDate, 4))%>">
				<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<% = CInt(Left(apstrSysDate, 4)) - URIAGE_YEARRANGE_PREV%>">
			</td>
		</tr>
		<tr>
			<td class="cell_field cell_select_field">
				<%
				'期間Toセレクトボックス
				%>
				<%  Call csDateToHtml(apstrSelNenT, _
									  apstrSelGetuYT, apstrSelGetuMT, _
									  apstrSelYT, apstrSelMT, apstrSelDT, _
									  cint(Left(apstrSysDate,4)), cint(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 200, 100, "対象To")%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<% = CInt(apstrSysYear) %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<% = CInt(apstrSysYear) - URIAGE_YEARRANGE_PREV%>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<% = CInt(left(apstrSysMonth,4)) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<% = CInt(left(apstrSysMonth,4)) - URIAGE_YEARRANGE_PREV%>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_To"     value="<% = CInt(Left(apstrSysDate, 4))%>">
				<input type="hidden" id="idTaCommon_MinYear_Day_To"     value="<% = CInt(Left(apstrSysDate, 4)) - URIAGE_YEARRANGE_PREV%>">
			</td>
		</tr>
		<!-- 表示条件 -->
<% '店舗ﾛｸﾞｲﾝ時、表示順、表示区分非表示
	Dim xRowspan
	If CInt(apintKbn) = 1 Then 
		xRowSpan = "4"
	Else
		xRowSpan = "2"
	End If %>
		<tr>
			<td class="common_search_cell_header" rowspan=<%=xRowSpan%>>表示条件</td>
			<td class="cell_field cell_select_field">
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1" <% if cstr(apstrUriage) = "1" then %> checked <% end if %>>
				<label for="rdoUriage_1">純売上(税込)</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2" <% if cstr(apstrUriage) = "2" then %> checked <% end if %>>
				<label for="rdoUriage_2">純売上(税抜)</label><br>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3" <% if cstr(apstrUriage) = "3" then %> checked <% end if %>>
				<label for="rdoUriage_3">総売上(税込)</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4" <% if cstr(apstrUriage) = "4" then %> checked <% end if %>>
				<label for="rdoUriage_4">総売上(税抜)</label>
			</td>
						
		</tr>
<% '店舗ﾛｸﾞｲﾝ時、表示順、表示区分非表示
	If CInt(apintKbn) = 1 Then %>		
		<tr>
			<td class="cell_field cell_select_field">
				<input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% if cstr(apstrSort) = "1" then %> checked <% end if %>>
				<label for="rdoSort_1">地区別</label>
				<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% if cstr(apstrSort) = "2" then %> checked <% end if %>>
				<label for="rdoSort_2">業態別</label>
				<% '本部ﾛｸﾞｲﾝ時、FC店が存在する場合のみ表示 %>
				<% If apintFcKbn = 0 and Trim(CStr(Session("wk_ComType"))) <> "4" Then %>
					<% If apblnFCTenpoExistFlg = True Then %>
				<input type="radio" value="4" name="rdoSort" id="rdoSort_4" <% if cstr(apstrSort) = "4" then %> checked <% end if %>>
				<label for="rdoSort_4">直営／ＦＣ別</label>				
					<% End If %>
				<% End If %>
				<input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% if cstr(apstrSort) = "3" then %> checked <% end if %>>
				<label for="rdoSort_3">店舗別</label>
			</td>
		</tr>		
		<tr>
			<td class="cell_field cell_select_field">
				<input type="radio" value="1" name="rdoSequence" id="rdoSequence_1" <% if cstr(apstrSequence) = "1" then %> checked <% end if %>>
				<label for="rdoSequence_1">店舗順</label>
				<input type="radio" value="2" name="rdoSequence" id="rdoSequence_2" <% if cstr(apstrSequence) = "2" then %> checked <% end if %>>
				<label for="rdoSequence_2">金額順</label>
				<input type="radio" value="3" name="rdoSequence" id="rdoSequence_3" <% if cstr(apstrSequence) = "3" then %> checked <% end if %>>
				<label for="rdoSequence_3">客数順</label>
				<input type="radio" value="4" name="rdoSequence" id="rdoSequence_4" <% if cstr(apstrSequence) = "4" then %> checked <% end if %>>
				<label for="rdoSequence_4">客単価順</label>
			</td>
		</tr>
<%  End If %>
		<tr>
			<td class="cell_field cell_select_field">
				<input type="checkbox" name="chkFormat" id="chkFormat" value="1" <%= cfCompareToChecked(Cstr(apstrFormatFlg), "1")%>>
				<label for="chkFormat">売上データ：原価金額が税込</label>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">累計表示</td>
			<td class="cell_field cell_select_field" nowrap>
				<input type="radio" value="1" name="rdoRuikei" id="rdoRuikei_1" <% if cstr(apstrRuikei) = "1" then %> checked <% end if %>>
				<label for="rdoRuikei_1">有</label>
				<input type="radio" value="0" name="rdoRuikei" id="rdoRuikei_2" <% if cstr(apstrRuikei) = "0" then %> checked <% end if %>>
				<label for="rdoRuikei_2">無</label>&nbsp;※年度表示では累計表示はありません
			</td>
			
		</tr>		
		<tr>
			<td class="common_search_cell_header">既存店合計</td>
			<td class="cell_field cell_select_field">
				<input type="radio" value="0" name="rdoKizon" id="rdoKizon_1" <% if cstr(apstrKizon) = "0" then %> checked <% end if %>>
				<label for="rdoKizon_1">不要</label>
				<input type="radio" value="1" name="rdoKizon" id="rdoKizon_2" <% if cstr(apstrKizon) = "1" then %> checked <% end if %>>
				<label for="rdoKizon_2">店舗単位除外</label>
				<input type="radio" value="2" name="rdoKizon" id="rdoKizon_3" <% if cstr(apstrKizon) = "2" then %> checked <% end if %>>
				<label for="rdoKizon_3">日付単位除外</label>
			</td>
			
		</tr>
		<tr>
			<td class="common_search_cell_header" nowrap>出力フォーマット</td>
			<td class="cell_field cell_select_field">
				<input type="radio" value="0" name="rdoFormat" id="rdoFormat_1" <% if cstr(apstrFormat) = "0" then %> checked <% end if %>onchange="asOnChangeRdoFormat()">
				<label for="rdoFormat_1">No.1</label>
				<input type="radio" value="1" name="rdoFormat" id="rdoFormat_2" <% if cstr(apstrFormat) = "1" then %> checked <% end if %>onchange="asOnChangeRdoFormat()">
				<label for="rdoFormat_2">No.2</label>
				<input type="radio" value="2" name="rdoFormat" id="rdoFormat_3" <% if cstr(apstrFormat) = "2" then %> checked <% end if %>onchange="asOnChangeRdoFormat()">
				<label for="rdoFormat_3">No.3</label>
			</td>
		</tr>								
	</table>
  </td></tr>
  <tr><td>
  
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
			</td>
		</tr>
	</table>
  </td></tr>
  </table>
  
	<input type="hidden" name="hidSentakuKbn" value="1">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidBaseDate" value="<%=apstrKitenbi%>">
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidRdoJyoken"	value="<%=apstrKikan%>">
	<input type="hidden" name="hidRdoKikan"		value="<%=apstrShitei%>">
	<input type="hidden" name="hidRdoWeekDay"	value="<%=apstrWeekDayJyoken%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrSelYF%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrSelMF%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrSelDF%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrSelYT%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrSelMT%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrSelDT%>">
	<input type="hidden" name="hidRdoUriage"	value="<%=apstrUriage%>">
	<input type="hidden" name="hidRdoSort"		value="<%=apstrSort%>">
	<input type="hidden" name="hidRdoSequence"	value="<%=apstrSequence%>">
	<input type="hidden" name="hidRdoRuikei"	value="<%=apstrRuikei%>">
	<input type="hidden" name="hidRdoKizon"		value="<%=apstrKizon%>">
	<input type="hidden" name="hidRdoFormat"	value="<%=apstrFormat%>">
	<input type="hidden" name="hidChkFormatFlg" value="<%=apstrFormatFlg%>">
	<input type="hidden" name="hidSelTenpo"		value="<%=apstrTenpo%>">
	<input type="hidden" name="hidSelKigyo"		value="<%=apstrKigyo%>">
	
<!-- 店舗ﾛｸﾞｲﾝ時のみ設定 -->
<% If CInt(apintKbn) <> 1 Then %>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
<% End If %>
		
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
　	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">
<%' カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	
	<input type="hidden" id="idSelect_Tenpo_HideIdName" name="Select_Tenpo_HideIdName" value="divKensakuMeisai">

	
<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>
 </form>
<%
End Sub
%>

<%
Function afFCTenpoExistCheck()
'************************************************************************
'*  関数名      : Sub afFCTenpoExistCheck() 
'*  機能概要    : 本部ﾛｸﾞｲﾝ時のFC店舗有無チェック
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.1.22 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xintTempCnt
Dim xarrTempTbl()

	afFCTenpoExistCheck = False

	'FC店の店舗数を取得
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, 0, 0, "M_店舗") & ")"
	xSql = xSql & "   AND 真FC区分 = 1"
	xSql = xSql & "   AND FCｵｰﾅｰ企業CD <> 0"
	
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)
		Case SQL_NG
			'ｴﾗｰ
			call csOutputLogTxt(err.number, "afFCTenpoExistCheck(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			apintErrFlg = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
			If xintTempCnt <> 0 Then
				apblnFCTenpoExistFlg = True
			End If
	End Select	

	afFCTenpoExistCheck = True

End Function
%>