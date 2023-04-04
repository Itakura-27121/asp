<!-- kensaku.asp -->
<!--#INCLUDE FILE="../../../food/ta/tar160/common_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : Rev 11.6.2 新規作成  by 池松
'*  　　　　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*                  : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                  : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd		'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
Dim apstrLogonId		'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrKessanD		'決算日
Dim apstrKessanM		'決算月
Dim apintKbn			'店舗区分
Dim apstrNendo			'年度
Dim apstrGetudo			'月度
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apstrDefYear		'システム日付-xTemp日(年)
Dim apstrDefMonth		'システム日付-xTemp日(月)
Dim apstrDefDay			'システム日付-xTemp日(日)
Dim apstrZeinuki		'売上税抜区分
Dim apstrBackURL		'自画面URL
Dim apblnFcTenpoDisplay	'FC店舗の存在ﾌﾗｸﾞ(True:本部ﾛｸﾞｲﾝでFC店舗が存在、False:それ以外)

'検索条件設定項目
Dim apstrKikan			'対象期間(年/月/日)
Dim apstrShitei			'対象期間(単日/範囲)
Dim apstrSelYF			'対象期間(FROM)年(日)
Dim apstrSelMF			'対象期間(FROM)月(日)
Dim apstrSelDF			'対象期間(FROM)日(日)
Dim apstrSelYT			'対象期間(TO)年(日)
Dim apstrSelMT			'対象期間(TO)月(日)
Dim apstrSelDT			'対象期間(TO)日(日)
Dim apstrSelNenF		'対象期間(FROM)年(年度)
Dim apstrSelNenT		'対象期間(TO)年(年度)
Dim apstrSelGetuYF		'対象期間(FROM)年(月度)
Dim apstrSelGetuYT		'対象期間(TO)年(月度)
Dim apstrSelGetuMF		'対象期間(FROM)月(月度)
Dim apstrSelGetuMT		'対象期間(TO)月(月度)
Dim apstrSysNendo		'システム日付の年度[yyyy]
Dim apstrSysGatsudo		'システム日付の月度[yyyy/mm]
Dim apstrPtn			'出力ﾊﾟﾀｰﾝ
Dim apstrChkUri			'税抜き区分
Dim apstrRank			'ﾗﾝｸ
Dim apstrChikuInit		'地区名称選択値
Dim apstrGyotaiInit		'業態名称選択値
Dim apstrFcOwnerInit	'FCｵｰﾅｰ企業名称選択値
Dim apstrTenpoInit		'店舗名選択値
Dim apstrSortChiku		'出力内容(地区)
Dim apstrSortGyotai		'出力内容(業態)
Dim apstrSortFcOwner	'出力内容(FCｵｰﾅｰ企業)
Dim apintShuturyoku		'出力内容(店舗)
Dim apstrTenpo			'抽出対象店舗CD
Dim apstrKigyo			'抽出対象企業CD
Dim apstrChikuGyotai	'抽出対象地区業態CD
Dim apstrOutputKbn		'出力区分
Dim apstrSort			'ｿｰﾄ順
Dim apstrSelKigyo		'選択企業CD
Dim apintKensakuFlg		'検索ﾌﾗｸﾞ

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrBackFlg
Dim apstrSeniMotoURL

'表示最小年
Dim apstrMinFromNenY        '年度指定時
Dim apstrMinFromGetuY       '月度指定時
Dim apstrMinFromYear        '日指定時

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_WIDTH_TD_CELL1 = "100px"
Const P_CON_WIDTH_TD_CELL2 = "350px"
Const P_CON_WIDTH_TD_CELL3 = "90px"
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.2 新規作成 by 池松
'************************************************************************
	'HTML作成
	if apintKbn = 1 then
		'本部ログイン時
		call asMakeSearchHTML
	else
		'店舗ログイン時
		call asMakeSearchHTMLForTenpo
	end if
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
'*  更新履歴　　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
	Dim xSql					'SQL文字列
	Dim xKensu	    			'件数
	Dim xData()					'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
    Dim xNendoFlg               '年度ﾌﾗｸﾞ
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
		   " From M_企業 LEFT JOIN M_企業修正 " & _
	       " ON M_企業.企業CD=M_企業修正.企業CD " & _
	       " Where M_企業.企業CD=" & aplngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,xKensu,xData,false)
	case SQL_NG
	'ｴﾗｰ
		apintErrFlg = SQL_NG
		Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintErrFlg = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	apstrKessanD = right("00" & xData(1,0),2) '決算日
	apstrKessanM = right("00" & xData(0,0),2) '決算月
	xNendoFlg    = xData(2,0)	'年度ﾌﾗｸﾞ
	apintGetudoFlg = xData(3,0)	'月度ﾌﾗｸﾞ

	'月度を検索
	call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,apstrGetudo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(apstrGetudo,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	if apintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if xData(xCol,0)="" or isNull(xData(xCol,0)) then
		xTemp = 0
	else
		xTemp = xData(xCol,0)
	end if
	apstrDefDay = Format(DateAdd("d",-1*CLng(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)

	'システム日付の年度・月度を取得
	Call csGetGetudo(apstrSysDate, apstrKessanD, apintGetudoFlg, apstrSysGatsudo)
	apstrSysNendo = cfGetTaisyoNendo(apstrSysGatsudo, apstrKessanM, apstrKessanD, xNendoFlg, apintGetudoFlg)


	afGetHiduke = true

End function
%>

<%
Function afGetUrikinZeinukiKubun()
'************************************************************************
'*  関数名　　　: Function afGetUrikinZeinukiKubun()
'*  機能概要　　: 売上金額税抜き計算区分を取得
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.1.18 commmon.aspから移行 by 神田
'************************************************************************
Dim xSql

	afGetUrikinZeinukiKubun = False

	xSql = "SELECT 売上金額税抜計算区分 " 
	xSql = xSql & "  FROM M_企業修正 " 
	xSql = xSql & " WHERE M_企業修正.企業CD = " & aplngKigyoCd
	'データ取得
	Select Case cfGetSearchData(xSql, apstrZeinuki, False)
		Case SQL_NG
		'ｴﾗｰ
			apintErrFlg = SQL_NG
			Call csOutputLogTxt(err.number, "afGetUrikinZeinukiKubun(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrFlg = 1
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetUrikinZeinukiKubun = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.2 新規作成  by 池松
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xArr
Dim xBackFlg    '戻り判定ﾌﾗｸﾞ
Dim xBackURL    '戻りURL

	'遷移回数取得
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
		
		xBackURL    = xArr("hidSeniMot")	'遷移元URL設定
		apstrKikan  = xArr("rdoDateJyoken")	'年/月/日
		apstrShitei = xArr("rdoDateKikan")	'単日/範囲

		'対象期間
		apstrSelNenF   = xArr("selFromYear")
		apstrSelGetuYF = xArr("selFromYear")
		apstrSelGetuMF = xArr("selFromMonth")
		apstrSelYF     = xArr("selFromYear")
		apstrSelMF     = xArr("selFromMonth")
		apstrSelDF     = xArr("selFromDay")
		If apstrShitei = 2 Then
			apstrSelNenT   = xArr("selToYear")
			apstrSelGetuYT = xArr("selToYear")
			apstrSelGetuMT = xArr("selToMonth")
			apstrSelYT     = xArr("selToYear")
			apstrSelMT     = xArr("selToMonth")
			apstrSelDT     = xArr("selToDay")
		End If
	
		apstrRank        = xArr("selRankList")			'ﾗﾝｸ
		apstrPtn         = xArr("rdoPrevTani")			'出力区分
		apstrTenpo       = xArr("MeisaiselTenpo")		'抽出対象店舗CD
		apstrKigyo       = xArr("MeisaiselKigyo")		'抽出対象企業CD
		apstrChikuGyotai = xArr("MeisaiselChikuGyotai") '抽出対象地区業態CD
		apstrSort        = xArr("rdoSortABC")			'出力順
		apstrSelKigyo    = xArr("KigyoCd")				'選択企業
		apstrChkUri      = xArr("chkZeinukiKbn")		'税抜区分
		apstrOutputKbn   = xArr("rdoTenpoTani")			'出力区分
		If CStr(apstrOutputKbn) = "5" Then
			'詳細分析用値からtar160用に戻す
			apstrOutputKbn = "4"
		End If
		apstrChikuInit   = xArr("selChikuList")			'地区選択初期値
		apstrGyotaiInit  = xArr("selGyotaiList")		'業態選択初期値
		apstrFcOwnerInit = xArr("selKigyoFcOwnerList")	'FCｵｰﾅｰ企業名称選択値
		apstrTenpoInit   = xArr("TenpoCd")				'店舗選択初期値
		apstrSortChiku   = xArr("rdoListChiku")			'地区出力内容
		apstrSortGyotai  = xArr("rdoListGyotai")		'業態出力内容
		apstrSortFcOwner = xArr("rdoListFc")			'FCｵｰﾅｰ企業出力内容
		apintShuturyoku  = xArr("rdoShuturyoku")		'店舗出力内容
		
		'検索フラグ取得
		apintKensakuFlg = xArr("nextSearchExecuteFlg")

		'渡された引数(年度)が初期値より対象期間の範囲外だった場合、ｴﾗｰ
		Dim xChkNendo
		Select Case apstrKikan
			Case 1  '年度
				xChkNendo = apstrDefYear
			Case 2  '月度
				xChkNendo = Left(apstrDefMonth, 4)
			Case Else '日
				xChkNendo = Left(apstrDefDay, 4)
		End Select
	
		If CLng(xChkNendo) < CLng(apstrSelNenF) Then
			'対象期間が範囲外の場合、ｴﾗｰｺｰﾄﾞ設定
			apintErrFlg = 8
		End If
	End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
	
	'初期値設定
	If apstrKikan  = "" Then apstrKikan  = 3 End If
	If apstrShitei = "" Then apstrShitei = 2 End If
	If apstrPtn    = "" Then apstrPtn    = 1 End If 
	
	'戻り遷移以外かつABC分析、時間帯ABC分析、商品別売上推移表以外からの遷移の場合「店舗別」をセット
'	If xBackFlg <> 1 and _
'	   LCase(apstrSeniMotoURL) <> "../tar16" & apintFcKbn & "/default.asp" and _
'	   LCase(apstrSeniMotoURL) <> "../tar38" & apintFcKbn & "/default.asp" and _
'	   LCase(apstrSeniMotoURL) <> "../tar63" & apintFcKbn & "/default.asp" Then
	If xBackFlg <> 1 and _
	   LCase(apstrSeniMotoURL) <> "../tar16" & apintFcKbn & "/default.asp" and _
	   LCase(apstrSeniMotoURL) <> "../tar38" & apintFcKbn & "/default.asp" and _
	   LCase(apstrSeniMotoURL) <> "../tar63" & apintFcKbn & "/default.asp" and _
	   LCase(apstrSeniMotoURL) <> "../tar17" & apintFcKbn & "/default.asp" Then
		apstrOutputKbn = 3
	Else
		If apstrOutputKbn = ""  Then apstrOutputKbn = 3 End If
	End If
	
	If apstrRank        = "" Then apstrRank        = "NOSELECT" End If
	If apstrSortChiku   = "" Then apstrSortChiku   = 1   End If
	If apstrSortGyotai  = "" Then apstrSortGyotai  = 1   End If
	If apstrSortFcOwner = "" Then apstrSortFcOwner = 1   End If
	If apstrSort        = "" Then apstrSort        = 1   End If
	If apstrGyotaiInit  = "" Then apstrGyotaiInit  = "0" End If
	If apstrFcOwnerInit = "" Then apstrFcOwnerInit = "0" End If
	If apstrChikuInit   = "" Then apstrChikuInit   = "0" End If
	If apstrTenpoInit   = "" Then apstrTenpoInit   = "0" End If
	'地区・業態別で遷移の場合、店舗は「選択なし」
	If CLng(apstrOutputKbn) <> 3 Then
		apstrTenpoInit = "0"
	End If
	If apstrSelKigyo = ""   Then apstrSelKigyo = "0"    End If
	
	If apintKbn = 1 Then
		If apintShuturyoku = "" Then apintShuturyoku = 2    End If
	Else
		'店舗ﾛｸﾞｲﾝ時は出力区分は"0"(店舗明細)
		apintShuturyoku = 0
	End If
	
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

    '参照日付を考慮した初期値を取得する
    Call asGetSanshoYearFrom(request("hidDispCount"))

End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.2 新規作成  by 池松
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xColHeight
Dim xTblHeight
Dim xMultipleSize
Dim xYear
Dim xMonth
Dim xDay
Dim xDivHeight

	If apintFcKbn = 0 Or apintFcKbn = 3 Then
		xTblHeight = "112px"
		xColHeight = "84px"
		xMultipleSize = 5
		xDivHeight = "240px"
	Else
		xTblHeight = "84px"
		xColHeight = "56px"
		xMultipleSize = 3
		xDivHeight = "260px"
	End If
	
	'検索条件を設定
	Call asSetSearchItem()
	
	'対象期間が範囲外の場合、ｴﾗｰ画面を表示し処理を終了する
	If apintErrFlg = 8 Then
		Call asEditError(apintErrFlg)
		Exit Sub
	End If
%>
<%'HTML本文開始%>
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPgId%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<%'検索条件ヘッダ%>
<table width="100%">
<tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
<%' 検索条件 %>
		<td class="common_search_cell_header" rowspan="4" width="<% = P_CON_WIDTH_TD_CELL1 %>">対象期間</td>
		<td class="cell_field" width="<% = P_CON_WIDTH_TD_CELL2 %>">
<%		If apstrKikan = "" Then
			Call csDateJyokenHtml(3)
		Else
			Call csDateJyokenHtml(CLng(apstrKikan))
		End If %>
		</td>
		<td class="common_search_cell_header" width="<% = P_CON_WIDTH_TD_CELL3 %>">ランク選択</td>
		<td class="cell_field"style="WIDTH:340px">
			<select size="1" name="selRankList" style="WIDTH:80px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="A" <% if apstrRank = "A" then %> selected <% end if %>>A</option>
				<option value="B" <% if apstrRank = "B" then %> selected <% end if %>>B</option>
				<option value="C" <% if apstrRank = "C" then %> selected <% end if %>>C</option>
			</select>
		</td>
	</tr>
	<tr>
	<%' 対象期間 %>
		<td class="cell_field">
<%		If apstrShitei = "" Then
			Call csDateKikanHtml(2) 
		Else
			Call csDateKikanHtml(CLng(apstrShitei))
		End If %>
		</td>
	<%' 出力区分によって切替 %>
		<td rowspan="4" colspan="2" class="cell_nomargin cell_nopadding cell_field">

<!-- 企業選択(FCｼﾞｰ・ｻﾞｰのみ) -->	  
<%		'選択企業CD初期値設定
		If apstrSelKigyo = "" Then
			'空の場合、"0"(選択なし)を設定する
			apstrSelKigyo = "0"
		End If
   
		If apintFcKbn = 1 Then 'FCｻﾞｰ %>
			<table width="100%" height="28px">
			<tr>
				<td class='common_search_cell_header' width="89px">企業名(R)</td>
				<td class='cell_field'>
					<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
				</td>
			</tr>
			</table>
<%		ElseIf apintFcKbn = 2 Then 'FCｼﾞｰ %>
			<table width="100%" height="28px">
			<tr>
				<td class='common_search_cell_header' width="89px">企業名(E)</td>
				<td class='cell_field'>
					<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
				</td>
			</tr>
			</table>
<%		End If %>

			<%'◆選択 = "地区別"◆%>
			<div id="areaTiku" style="display:none;">
				<table width="100%" height="<%=xTblHeight%>">
				<%'地区名%>
				<tr>
					<td class='common_search_cell_header' height="84px" width="89px">地区名</td>
					<td class='cell_field'>
						<select name='selChikuList' id="idChikuSelector" class='sel_100per' multiple size='<%=xMultipleSize%>'></select>
						<input type="hidden" id="idSelect_Chiku_InitValue"name="Select_Chiku_InitValue" value="<%=apstrChikuInit%>">
					</td>
				</tr>
				<%'出力内容%>
				<tr>
					<td class='common_search_cell_header'>出力内容</td>
					<td class='cell_field' nowrap>
						<input type='radio' value='1' name='rdoListChiku' id='rdoListChiku_1' 
							<% if apstrSortChiku = 1 then %> checked <% end if %>>
						<label for='rdoListChiku_1'>店舗明細</label>
						<input type='radio' value='2' name='rdoListChiku' id='rdoListChiku_2' 
							<% if apstrSortChiku = 2 then %> checked <% end if %>>
						<label for='rdoListChiku_2'>合計のみ</label>
					</td>
				</tr>
				</table>
			</div>

			<%'◆選択 = "業態別"◆%>
			<div id="areaGyotai" style="display:none">
				<table width="100%" height="<%=xTblHeight%>">
				<%'業態名%>
				<tr>
					<td class='common_search_cell_header' height="<%=xColHeight%>" width="89px">業態名</td>
					<td class='cell_field' height="<%=xColHeight%>">
						<select name='selGyotaiList' id='idGyotaiSelector' class='sel_100per' multiple size='<%=xMultipleSize%>'></select>
						<input type="hidden" id="idSelect_Gyotai_InitValue" name="Select_Gyotai_InitValue" value="<%=apstrGyotaiInit%>">
					</td>
				</tr>
				<%'出力内容%>
				<tr>
					<td class='common_search_cell_header'>出力内容</td>
					<td class='cell_field' nowrap>
						<input type='radio' value='1' name='rdoListGyotai' id='rdoListGyotai_1' 
							<% if apstrSortGyotai = 1 then %> checked <% end if %>>
						<label for='rdoListGyotai_1'>店舗明細</label>
						<input type='radio' value='2' name='rdoListGyotai' id='rdoListGyotai_2'
							<% if apstrSortGyotai = 2 then %> checked <% end if %>>
						<label for='rdoListGyotai_2'>合計のみ</label>
					</td>
				</tr>
				</table>
			</div>

			<%'◆選択 = "直営／ＦＣ別"◆%>
<%		If apblnFcTenpoDisplay Then %>
			<div id="areaFc" style="display:none">
				<table width="100%" height="<%=xTblHeight%>">
				<%'企業名%>
				<tr>
					<td class='common_search_cell_header' height="<%=xColHeight%>" width="89px">企業名</td>
					<td class='cell_field' height="<%=xColHeight%>">
						<select name='selKigyoFcOwnerList' id='idKigyoFcOwnerSelector' class='sel_100per' multiple size='<%=xMultipleSize%>'></select>
						<input type="hidden" id="idSelect_KigyoFcOwner_InitValue" name="Select_KigyoFcOwner_InitValue" value="<%=apstrFcOwnerInit%>">
					</td>
				</tr>
				<%'出力内容%>
				<tr>
					<td class='common_search_cell_header'>出力内容</td>
					<td class='cell_field' nowrap>
						<input type='radio' value='1' name='rdoListFc' id='rdoListFc_1' 
							<% if apstrSortFcOwner = 1 then %> checked <% end if %>>
						<label for='rdoListFc_1'>店舗明細</label>
						<input type='radio' value='2' name='rdoListFc' id='rdoListFc_2'
							<% if apstrSortFcOwner = 2 then %> checked <% end if %>>
						<label for='rdoListFc_2'>合計のみ</label>
					</td>
				</tr>
				</table>
			</div>
<%		End If %>

			<%'◆選択 = "店舗別"%>
			<div id="areaTenpo" style="display:none">
				<table width="100%" height="<%=xTblHeight%>">
				<%'店舗名%>
<%		Select Case apintFcKbn 
			Case 0, 3 '本部&SVR %>
				<tr>
					<td class="cell_header_search" height="<%=xColHeight%>" width="89px">店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
						 class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
					</td>
					<td class="cell_field" height="<%=xColHeight%>">
						<select class="sel_100per" id="idTenpoSelector" name="selTenpoList" multiple size='<%=xMultipleSize%>'></select>
						<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
<%				If apintFcKbn = 0 Then %>
						<input type="hidden" name="selKigyo" value="<%=aplngKigyoCd%>">
<%				elseIf apintFcKbn = 3 Then %>
						<input type="hidden" name="selKigyo" value="0">
<%				end If %>
					</td>
				</tr>
<%			Case 1, 2 'FCｼﾞｰｻﾞｰ %>
				<tr>
					<td class="cell_header_search" height="<%=xColHeight%>"style="WIDTH:89px">店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
						 class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
					</td>
					<td class="cell_field" height="<%=xColHeight%>">
						<select class="sel_100per" id="idTenpoSelector" name="selTenpoList" multiple size='<%=xMultipleSize%>'></select>
						<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
					</td>
				</tr>
<%		End Select %>
				<%'出力内容%>
				<tr>
					<td class="common_search_cell_header">出力内容</td>
					<td class="cell_field">
						<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0"
							<% if apintShuturyoku = 0 then %> checked <% end if %>>
						<label for="rdoShuturyoku_0">店舗明細</label>
						<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1"
							<% if apintShuturyoku = 1 then %> checked <% end if %>>
						<label for="rdoShuturyoku_1">総合計</label>
						<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2"
							<% if apintShuturyoku = 2 then %> checked <% end if %>>
						<label for="rdoShuturyoku_2">店舗明細＋総合計</label>
					</td>
				</tr>	 
				</table>
			</div>

		</td>
	</tr>
	<tr>
	<%'対象日(FROM)%>
		<td class="cell_field">
			<%Call csDateFromHtml(apstrSelNenF, apstrSelGetuYF, apstrSelGetuMF, _
			                      apstrSelYF, apstrSelMF, apstrSelDF, _
			                      CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象From")%>
		</td>
	</tr>
	<tr>
	<%'対象日(TO)%>
		<td class="cell_field">
			<%Call csDateToHtml(apstrSelNenT, apstrSelGetuYT, apstrSelGetuMT, _
			                    apstrSelYT, apstrSelMT, apstrSelDT, _
			                    CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象To")%>
		</td>
	</tr>
	<tr>
	<%'出力パターン%>
		<td class="common_search_cell_header">出力パターン</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoPrevTani" id="rdoPrevTani_1" <% if apstrPtn = 1 Then %> checked <% End If %>>
			<label for="rdoPrevTani_1">メニュー別</label>
			<input type="radio" value="2" name="rdoPrevTani" id="rdoPrevTani_2" <% if apstrPtn = 2 Then %> checked <% End If %>>
			<label for="rdoPrevTani_2">部門別</label>
			<input type="radio" value="3" name="rdoPrevTani" id="rdoPrevTani_3" <% if apstrPtn = 3 Then %> checked <% End If %>>
			<label for="rdoPrevTani_3">グループ別</label>
		</td>
	</tr>
	<tr>
	<%'出力区分%>
		<td class='common_search_cell_header' width='<%= P_CON_WIDTH_TD_CELL1 %>'>出力区分</td>
		<td class='cell_field' width='<% = P_CON_WIDTH_TD_CELL2 %>' style="white-space:nowrap;">
			<input type='radio' value='1' name='rdoTenpoTani' id='rdoTenpoTani_1' onclick='asKbnChange(0)' 
				<% If apstrOutputKbn = 1 Then %> checked <% End If %>>
			<label for='rdoTenpoTani_1'>地区別</label>
			<input type='radio' value='2' name='rdoTenpoTani' id='rdoTenpoTani_2' onclick='asKbnChange(1)'
				<% If apstrOutputKbn = 2 Then %> checked <% End If %>>
			<label for='rdoTenpoTani_2'>業態別</label>
<%		If apblnFcTenpoDisplay Then%>
			<input type='radio' value='4' name='rdoTenpoTani' id='rdoTenpoTani_4' onclick='asKbnChange(3)'
				<% If apstrOutputKbn = 4 Then %> checked <% End If %>>
			<label for='rdoTenpoTani_4'>直営／ＦＣ別</label>
<%		End If%>
			<input type='radio' value='3' name='rdoTenpoTani' id='rdoTenpoTani_3' onclick='asKbnChange(2)'
				<% If apstrOutputKbn = 3 Then %> checked <% End If %>>
			<label for='rdoTenpoTani_3'>店舗別</label>
		</td>
	<%'出力順%>
		<td class="common_search_cell_header">出力順</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% If apstrSort = 1 Then %> checked <% End If %>>
			<label for="rdoSort_1">金額順</label> 
			<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apstrSort = 2 Then %> checked <% End If %>>
			<label for="rdoSort_2">数量順</label>
			<input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% If apstrSort = 3 Then %> checked <% End If %>>
			<label for="rdoSort_3">粗利順</label>
		</td>
	</tr>
	<%'売上金額%>
<%	If apstrZeinuki = "1" Then %>
	<tr>
		<td class="common_search_cell_header" width="<%= P_CON_WIDTH_TD_CELL1 %>">売上金額</td>
		<td class="cell_field" colspan="3">
			<input type="checkbox" name="chkZeinukiKbn" id="chkZeinukiKbn" 
			 onclick="if(chkZeinukiKbn.checked==true){chkZeinukiKbn.value = 1;}"
				<% If CStr(apstrChkUri) = "1" Then %> checked <% End If %>>
			<label for="chkZeinukiKbn">税抜き計算&nbsp&nbsp&nbsp&nbsp※【売上金額】税込⇒税抜への変換</label>
		</td>
	</tr>	
<%	End If %>
	</table>
</td></tr>
  <tr>
  <td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If    
%>
	<%'ﾘｾｯﾄﾎﾞﾀﾝ%>
	<table align="right">
	<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		 onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />		     
	</td></tr>
	</table>
</td></tr>
</table>
<%	'共通hidden項目作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub
%>

<%
Sub asMakeSearchHTMLForTenpo()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTMLForTenpo() 
'*  機能概要    : HTML文作成(店舗ログイン時)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.2 新規作成  by 池松
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xYear
Dim xMonth
Dim xDay

	'検索条件を設定
	Call asSetSearchItem()
	
	'対象期間が範囲外の場合、ｴﾗｰ画面を表示し処理を終了する
	If apintErrFlg = 8 Then
		Call asEditError(apintErrFlg)
		Exit Sub
	End If
%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPgId%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	    <tr>
<!-- 対象期間 -->
		  <td class="common_search_cell_header" width="100px" rowspan="4">対象期間</td>
		  <td class="cell_field">
			<%  if apstrKikan = "" then 
					Call csDateJyokenHtml(3)
				else
					Call csDateJyokenHtml(CLng(apstrKikan))
				end if
			%>
		  </td>
		</tr>
		<tr>
	<!-- 検索条件 -->
		  <td class="cell_field">
			<%  if apstrShitei = "" then
					Call csDateKikanHtml(2) 
				else
					Call csDateKikanHtml(CLng(apstrShitei))
				end if 
			%>
		  </td>
	    </tr>
	    <tr>
	<!-- 対象日(FROM) -->
		  <td class="cell_field">
		    <%Call csDateFromHtml(apstrSelNenF, apstrSelGetuYF, apstrSelGetuMF, _
								  apstrSelYF, apstrSelMF, apstrSelDF, _
								  CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象From")%>
		  </td>
		</tr>
	    <tr>
	<!-- 対象日(TO) -->
		  <td class="cell_field">
		    <%Call csDateToHtml(apstrSelNenT, apstrSelGetuYT, apstrSelGetuMT, _
								apstrSelYT, apstrSelMT, apstrSelDT, _
								CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象To")%>
		  </td>
		</tr>
		<tr>
	<!-- 出力パターン -->
		  <td class="common_search_cell_header">出力パターン</td>
		  <td class="cell_field">
			<input type="radio" value="1" name="rdoPrevTani" id="rdoPrevTani_1" <% if apstrPtn = 1 then %> checked <% end if %>>
			  <label for="rdoPrevTani_1">メニュー別</label>
			<input type="radio" value="2" name="rdoPrevTani" id="rdoPrevTani_2" <% if apstrPtn = 2 then %> checked <% end if %>>
			  <label for="rdoPrevTani_2">部門別</label>
			<input type="radio" value="3" name="rdoPrevTani" id="rdoPrevTani_3" <% if apstrPtn = 3 then %> checked <% end if %>>
			  <label for="rdoPrevTani_3">グループ別</label>
		  </td>
		</tr>
		<tr>
	<!-- ランク選択 -->
	  	  <td class="common_search_cell_header">ランク選択</td>
		  <td class="cell_field">
			<select size="1" name="selRankList" style="WIDTH:80px">
			  <option value="NOSELECT" selected>選択なし</option>
			  <option value="A" <% if apstrRank = "A" then %> selected <% end if %>>A</option>
			  <option value="B" <% if apstrRank = "B" then %> selected <% end if %>>B</option>
			  <option value="C" <% if apstrRank = "C" then %> selected <% end if %>>C</option>
			</select>
		  </td>
		</tr>
		<tr>
	<!-- 出力順 -->
	  	  <td class="common_search_cell_header">出力順</td>
		  <td class="cell_field">
			<input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% if apstrSort = 1 then %> checked <% end if %>>
			  <label for="rdoSort_1">金額順</label> 
			<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% if apstrSort = 2 then %> checked <% end if %>>
			  <label for="rdoSort_2">数量順</label>
			<input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% if apstrSort = 3 then %> checked <% end if %>>
			  <label for="rdoSort_3">粗利順</label>
		  </td>
		</tr>
<%  if apstrZeinuki = "1" then %>
		  <tr>
			<td class="common_search_cell_header">売上金額</td>
			<td class="cell_field">
				<input type="checkbox" name="chkZeinukiKbn" id="chkZeinukiKbn" 
				       onclick="if(chkZeinukiKbn.checked==true){chkZeinukiKbn.value = 1;}"
				       <% if cstr(apstrChkUri) = "1" then %> checked <% end if %>>
				<label for="chkZeinukiKbn">税抜き計算&nbsp&nbsp&nbsp&nbsp※【売上金額】税込⇒税抜への変換</label>
			</td>
		  </tr>
<%	end if %>
      </table>
  </td></tr>
   <tr>
  <td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If    
%>
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			 onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();">
		</td></tr>
	</table>
  </td></tr>
  </table>
  
<!-- 店舗ログイン時必要隠し項目 -->
      <input type="hidden" name="selKigyo" value="<% = aplngKigyoCd %>">
	  <input type="hidden" name="selTenpoList" 
		     value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">  
<%  '共通hidden項目作成
    Call asMakeCommonHiddenHTML() %>
  </form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: HTML文作成(本部・店舗共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　  : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
%>
	<input type="hidden" name="hidTenpoKbn" value="<% = apintKbn %>">
<%'検索条件Cookie保存用hidden%>
	<input type="hidden" name="hidselMeisaiTenpo"  value="<%=apstrTenpo%>">
	<input type="hidden" name="hidselMeisaiKigyo"  value="<%=apstrKigyo%>">
	<input type="hidden" name="hidselMeisaiChiGyo" value="<%=apstrChikuGyotai%>">
	<input type="hidden" name="hidSelRank"         value="<%=apstrRank%>">
	<input type="hidden" name="hidRdoSort"         value="<%=apstrSort%>">
	<input type="hidden" name="hidRdoJyoken"       value="<%=apstrKikan%>">
	<input type="hidden" name="hidRdoKikan"        value="<%=apstrShitei%>">
	<input type="hidden" name="hidRdoPtn"          value="<%=apstrPtn%>">
	<input type="hidden" name="hidSelYF"           value="<%=apstrSelYF%>">
	<input type="hidden" name="hidSelMF"           value="<%=apstrSelMF%>">
	<input type="hidden" name="hidSelDF"           value="<%=apstrSelDF%>">
	<input type="hidden" name="hidSelYT"           value="<%=apstrSelYT%>">
	<input type="hidden" name="hidSelMT"           value="<%=apstrSelMT%>">
	<input type="hidden" name="hidSelDT"           value="<%=apstrSelDT%>">
	<input type="hidden" name="hidRdoOutKbn"       value="<%=apstrOutputKbn%>">
	<input type="hidden" name="hidChkUri"          value="<%=apstrChkUri%>">
	<input type="hidden" name="hidSelKigyo"        value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidSelTenpo"        value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidSelChiku"        value="<%=apstrChikuInit%>">
	<input type="hidden" name="hidSelGyotai"       value="<%=apstrGyotaiInit%>">
	<input type="hidden" name="hidSelKigyoFcOwner" value="<%=apstrFcOwnerInit%>">
	<input type="hidden" name="hidRdoSortChiku"    value="<%=apstrSortChiku%>">
	<input type="hidden" name="hidRdoSortGyotai"   value="<%=apstrSortGyotai%>">
	<input type="hidden" name="hidRdoSortFcOwner"  value="<%=apstrSortFcOwner%>">
	<input type="hidden" name="hidRdoShuturyoku"   value="<%=apintShuturyoku%>">

<%'各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目(本部ﾛｸﾞｲﾝ時のみ)%>
<%  If apintKbn = 1 Then %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
<%  End If %>
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
<%' カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">

<%'対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用%>
	<%'FROM対象期間の年Select範囲%>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%=apstrSysNendo%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%=Left(apstrSysGatsudo, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<%=Left(apstrSysDate, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%=apstrMinFromYear%>">
	<%'TO対象期間の年Select範囲%>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"     value="<%=apstrSysNendo%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"     value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To"   value="<%=Left(apstrSysGatsudo, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_To"       value="<%=Left(apstrSysDate, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<%=apstrMinFromYear%>">
<%'PDF帳票設定用%>
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<%'参照期間取得を複数回行わないように制御する隠し項目 %>
	<input type="hidden" id="idSanshoSel"   value="">

<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
End Sub
%>
<%
Sub asGetSanshoYearFrom(ByVal vDispCount)
'************************************************************************
'*  関数名      : Sub asGetSanshoYearFrom()
'*  機能概要    : 参照日付を考慮した初期値を取得する
'*  引数        : vDispCount    : 遷移回数(IN)
'*  備考        : 他の売上系画面より遷移・・・セレクトボックスFrom年はシステム年-2年
'*  　　        : 上記以外・・・セレクトボックスFrom年は参照期間From年
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
    '年度・月度・日の最小値をそれぞれ設定する
    apstrMinFromNenY = CLng(apstrSysNendo) - URIAGE_YEARRANGE_PREV
    apstrMinFromGetuY = CLng(Left(apstrSysGatsudo, 4)) - URIAGE_YEARRANGE_PREV
    apstrMinFromYear = CLng(Left(apstrSysDate, 4)) - URIAGE_YEARRANGE_PREV

    'If vDispCount <> "" Then Exit Sub

    If Trim(Session("ComType")) = CON_ASPIT Then Exit Sub

    apstrMinFromNenY = apstrSanshoNendo
    '参照年度がシステム年度より大きくなる場合、システム年度をセット
    If CLng(apstrSanshoNendo) > CLng(apstrSysNendo) Then
        apstrMinFromNenY = CLng(apstrSysNendo)
    End If
    apstrMinFromGetuY = Left(apstrSanshoGatudo, 4)
    apstrMinFromYear = Left(apstrSanshoDay, 4)

End Sub    
%>