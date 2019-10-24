<!-- kensaku.asp -->
<!--#INCLUDE FILE="../../../food/ta/tar170/common_vbscript.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.6.17 新規作成  by 池松
'*  　　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************

'変数宣言
Dim aplngKigyoCd		'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
Dim apstrLogonId		'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrDefYear		'システム日付-xTemp日(年)
Dim apstrDefMonth		'システム日付-xTemp日(月)
Dim apstrDefDay			'システム日付-xTemp日(日)
Dim apstrKessanD		'決算日
Dim apstrKessanM		'決算月
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apintKBN			'店舗区分
Dim apstrNendo			'年度
Dim apstrGetudo         '月度
Dim apblnFcTenpoDisplay	'FC店舗の存在ﾌﾗｸﾞ(True:本部ﾛｸﾞｲﾝでFC店舗が存在、False:それ以外)
Dim apintOutKbn			'出力区分

'検索条件
Dim apstrKikan			'対象期間(年月日)
Dim apstrShitei			'対象期間(範囲/単日)
Dim apstrSelYF			'対象期間(FROM)年
Dim apstrSelMF			'対象期間(FROM)月
Dim apstrSelDF			'対象期間(FROM)日
Dim apstrSelYT			'対象期間(TO)年
Dim apstrSelMT			'対象期間(TO)月
Dim apstrSelDT			'対象期間(TO)日
Dim apstrSelNenF		'対象期間初期値(FROM)年度_年
Dim apstrSelNenT		'対象期間初期値(TO)年度_年
Dim apstrSelGetuYF		'対象期間初期値(FROM)月度_年
Dim apstrSelGetuYT		'対象期間初期値(TO)月度_年
Dim apstrSelGetuMF		'対象期間初期値(FROM)月度_月
Dim apstrSelGetuMT		'対象期間初期値(TO)月度_月
Dim apstrSysNendo		'システム日付の年度[yyyy]
Dim apstrSysGatsudo		'システム日付の月度[yyyy/mm]
Dim apstrSort			'出力順
Dim apstrRank			'ﾗﾝｸ
Dim apstrTenpoInit		'ﾏﾙﾁｾﾚｸﾄ店舗選択初期値
Dim apstrFcOwnerInit	'ﾏﾙﾁｾﾚｸﾄ直営/FC企業選択初期値
Dim apstrTenpo			'明細選択店舗CD(引数)
Dim apstrKigyo			'明細選択企業CD(引数)
Dim apstrFcKigyo		'明細選択FC企業CD(引数)
Dim apintKensakuFlg		'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)
Dim apstrSelKigyo		'企業ｾﾚｸﾄ選択初期値
Dim apstrShuturyoku		'出力内容(店舗別の場合)
Dim apstrShuturyoku_Fc	'出力内容(直営/FC別の場合)
Dim apstrFcChokuei		'出力区分[1:直営/FC別 / 2:店舗別]

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL		'自画面URL

'表示最小年
Dim apstrMinFromNenY        '年度指定時
Dim apstrMinFromGetuY       '月度指定時
Dim apstrMinFromYear        '日指定時
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.17 新規作成  by 池松
'************************************************************************
	'HTML作成
	If apintKBN = "1" Then
		'本部ログイン時
		Call asMakeSearchHTML()
	Else
		'店舗ログイン時
		Call asMakeSearchHTMLForTenpo()
	End If

End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 成功:True / 失敗:False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成  by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql		'SQL文字列
Dim xKensu		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xTemp
Dim xCol
Dim xGetudo		'月度
Dim xNendoFlg	'年度ﾌﾗｸﾞ
	
	afGetHiduke = False

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)

	'決算月・決算日を抽出
	xSql = "SELECT"
	xSql = xSql & "  M_企業.決算月,"
	xSql = xSql & "  M_企業.決算日,"
	xSql = xSql & "  M_企業.年度ﾌﾗｸﾞ,"
	xSql = xSql & "  M_企業.月度ﾌﾗｸﾞ,"
	xSql = xSql & "  ISNULL(M_企業修正.売上初期日付, 0),"
	xSql = xSql & "  ISNULL(M_企業修正.店舗売上初期日付, 0)"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " LEFT JOIN M_企業修正"
	xSql = xSql & "   ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD=" & aplngKigyoCd & "" 
	Select Case cfMkArraySearchData(xSql,xKensu,xData,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apintErrorCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrorCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	apstrKessanD   = Right("00" & xData(1,0),2) '決算日
	apstrKessanM   = Right("00" & xData(0,0),2) '決算月
	xNendoFlg      = xData(2,0)		'年度ﾌﾗｸﾞ
	apintGetudoFlg = xData(3,0)		'月度ﾌﾗｸﾞ

	'月度を検索
	Call csGetGetudo(apstrSysDate, apstrKessanD, apintGetudoFlg, xGetudo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(xGetudo, apstrKessanM, apstrKessanD, xNendoFlg, apintGetudoFlg)

	'初期表示日付を算出
	If apintKBN = "1" Then
		xCol = 4	'売上初期日付
	Else
		xCol = 5	'店舗売上初期日付
	End If
	
	If xData(xCol,0)="" or isNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	apstrDefDay = Format(DateAdd("d",-1*CLng(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDay, apstrKessanD, apintGetudoFlg, apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, apstrKessanM, apstrKessanD, xNendoFlg, apintGetudoFlg)

	'システム日付の年度・月度を取得
	Call csGetGetudo(apstrSysDate, apstrKessanD, apintGetudoFlg, apstrSysGatsudo)
	apstrSysNendo = cfGetTaisyoNendo(apstrSysGatsudo, apstrKessanM, apstrKessanD, xNendoFlg, apintGetudoFlg)

	afGetHiduke = True

End function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成  by 池松
'*  　　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'戻り先URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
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
		
		'Cookieからの値設定
		apstrRank          = xArr("selRankList")			'ﾗﾝｸ
		apstrKigyo         = xArr("MeisaiselKigyo")			'明細での選択企業CD
		apstrTenpo         = xArr("MeisaiselTenpo")			'明細での選択店舗CD
		apstrFcKigyo       = xArr("MeisaiselChikuGyotai")	'明細での選択FC企業CD
		apstrSort          = xArr("rdoSort")				'出力順
		apstrFcChokuei     = xArr("rdoFcChokuei")			'出力区分
		apstrSelKigyo      = xArr("KigyoCd")				'選択企業CD(ｼﾞｰｻﾞ時)
		apstrShuturyoku    = xArr("rdoShuturyoku")			'出力内容(店舗別の場合)
		apstrShuturyoku_Fc = xArr("rdoShuturyoku_Fc")		'出力内容(直営/FC別の場合)
		apstrTenpoInit     = xArr("TenpoCd")				'店舗ﾘｽﾄ
		apstrFcOwnerInit   = xArr("selKigyoFcOwnerList")	'直営/FCﾘｽﾄ
		If xBackFlg <> 1 And _
		   LCase(apstrSeniMotoURL) <> "../tar16" & apintFcKbn & "/default.asp" And _
		   CStr(xArr("rdoTenpoTani")) = "5" Then
			'ABC分析から、直営／ＦＣ別で遷移時
			apstrFcChokuei     = "1"							'出力区分
			apstrShuturyoku_Fc = CLng(xArr("rdoListFc")) - 1	'出力内容(直営/FC別の場合)
			apstrFcOwnerInit   = xArr("selKigyoFcOwnerList")	'直営/FCﾘｽﾄ
			apstrFcKigyo       = xArr("MeisaiselChikuGyotai")	'明細での選択FC企業CD
		End If

		'出力区分:直営/FC別の場合、選択店舗CDをリセット
		If CStr(apstrFcChokuei) = "1" Then
			apstrTenpoInit = 0
		End If
		
		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
	End If
	
	'初期値設定
	If apstrKikan = ""       Then apstrKikan = 3           End If '日度
	If apstrShitei = ""      Then apstrShitei = 2          End If '範囲
	If apstrRank = ""        Then apstrRank = "NOSELECT"   End If 'ﾗﾝｸ
	If apstrKigyo = ""       Then apstrKigyo = "0"         End If
	If apstrSort = ""        Then apstrSort = 1            End If 'ソート順
	If apstrFcChokuei = ""   Then apstrFcChokuei = 2       End If '出力区分
	If apintKBN = 1 Then
		If apstrShuturyoku = "" Then apstrShuturyoku = 2    End If
	Else
		'店舗ﾛｸﾞｲﾝ時は出力区分は"0"(店舗明細)
		apstrShuturyoku = 0
	End If
	If apstrShuturyoku_Fc = "" Then apstrShuturyoku_Fc = 0 End If
	
	'対象期間日付
	If apstrSelNenF = ""   Then apstrSelNenF = apstrDefYear End If
	If apstrSelNenT = ""   Then apstrSelNenT = apstrDefYear   End If
	If apstrSelGetuYF = "" Then apstrSelGetuYF = Left(apstrDefMonth, 4) End If
	If apstrSelGetuMF = "" Then apstrSelGetuMF = CStr(Right(apstrDefMonth, 2)) End If
	If apstrSelGetuYT = "" Then apstrSelGetuYT = Left(apstrDefMonth, 4) End If
	If apstrSelGetuMT = "" Then apstrSelGetuMT = CStr(Right(apstrDefMonth, 2)) End If
	If apstrSelYF = ""     Then apstrSelYF = Left(apstrDefDay, 4) End If
	If apstrSelMF = ""	   Then apstrSelMF = CStr(Mid(apstrDefDay, 6, 2)) End If
	If apstrSelDF = ""     Then apstrSelDF = CStr(Right(apstrDefDay, 2)) End If
	If apstrSelYT = ""     Then apstrSelYT = Left(apstrDefDay, 4) End If
	If apstrSelMT = ""     Then apstrSelMT = CStr(Mid(apstrDefDay, 6, 2)) End If
	If apstrSelDT = ""     Then apstrSelDT = CStr(Right(apstrDefDay, 2)) End If

	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)

    '参照日付を考慮した初期値を取得する
    Call asGetSanshoYearFrom(request("hidDispCount"))
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成(検索部分)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成  by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*            : Rev 15.6.4 <colgroup>廃止 by 田中
'*            : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
Dim xYear
Dim xMonth
Dim xDay
Dim xTenpoRowSpan
Dim xTenpoSize

	'検索条件を設定
	Call asSetSearchItem()

	'店舗のrowspanを設定
	Select Case apintFcKbn
		Case 0, 3 '本部
			xTenpoRowSpan = 5
			xTenpoSize    = 9
			If apblnFcTenpoDisplay Then
				xTenpoRowSpan = 6
				xTenpoSize    = 11
			End If
		Case Else 'ジー・ザー
			xTenpoRowSpan = 4
	End Select
%>

<%'HTML本文開始%>
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPgId%>/default.asp" target="_self"
 method="POST" onsubmit="return false">
<%'検索条件ヘッダ%>
<table width="100%">
<tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
<%' 対象期間(年度/月度/日) %>
		<td width="75px" class="common_search_cell_header" rowspan="4">対象期間</td>
<%' 検索条件 %>
		<td width="310px" class="cell_field">
	<%  If apstrKikan = "" Then
			Call csDateJyokenHtml(3)
		Else
			Call csDateJyokenHtml(CLng(apstrKikan))
		End If %>
		</td>
<%' ランク選択 %>
		<td width="85px" class="common_search_cell_header">ランク選択</td>
		<td width="auto" class="cell_field">
			<select size="1" name="selRankList" style="WIDTH:80px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="A" <% If apstrRank = "A" Then %> selected <% End If %>>A</option>
				<option value="B" <% If apstrRank = "B" Then %> selected <% End If %>>B</option>
				<option value="C" <% If apstrRank = "C" Then %> selected <% End If %>>C</option>
				<option value="D" <% If apstrRank = "D" Then %> selected <% End If %>>D</option>
			</select>
		</td>
	</tr>
	<tr>
<%' 対象期間(単日/範囲) %>
		<td class="cell_field">
	<%  If apstrShitei = "" Then
			Call csDateKikanHtml(2)
		Else
			Call csDateKikanHtml(CLng(apstrShitei))
		End If %>
		</td>

<%' 企業&店舗検索 %>
<% '選択企業CD初期値設定
	If apstrSelKigyo = "" Then
		'空の場合、"0"(選択なし)を設定する
		apstrSelKigyo = "0"
	End If

	Select Case apintFcKbn
	Case 0, 3 '本部 %>
		<td rowspan="<%=xTenpoRowSpan%>" class="cell_header_search TenpoSearchAreaOpener td-select-tenpo">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
				 class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field td-select-tenpo" rowspan="<%=xTenpoRowSpan%>">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
				<select class="sel_100per" id="idTenpoSelector" name="selTenpoList" multiple size="<%=xTenpoSize%>" style="display:none;"></select>
        <%    If apintFcKbn = 1 Then %>
				<input type="hidden" name="selKigyo" value="<% = aplngKigyoCd %>">
        <%		Else %>
				<input type="hidden" name="selKigyo" value="0">
    	<%    End If %>
        </td>
        <% If apblnFcTenpoDisplay Then%>
            <td rowspan="<%=xTenpoRowSpan%>" class="nodisp common_search_cell_header td-select-fc-owner">企業名</td>
            <td rowspan="<%=xTenpoRowSpan%>" class="nodisp cell_field td-select-fc-owner">
				<select name='selKigyoFcOwnerList' id='idKigyoFcOwnerSelector' class='sel_100per' multiple size='<%=xTenpoSize%>'></select>
				<input type="hidden" id="idSelect_KigyoFcOwner_InitValue" name="Select_KigyoFcOwner_InitValue" value="<%=apstrFcOwnerInit%>">
		</td>
        <% End If%>
<% Case 1 'FCｼﾞｰ %>
		<td class="common_search_cell_header">企業名(R)</td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
		</td>
<% Case 2 'FCｻﾞｰ %>
		<td class="common_search_cell_header">企業名(E)</td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
		</td>
<%	End Select %>
	</tr>

<%' 対象期間(FROM) %>
	<tr>
		<td class="cell_field">
			<%Call csDateFromHtml(apstrSelNenF, apstrSelGetuYF, apstrSelGetuMF, _
			                      apstrSelYF, apstrSelMF, apstrSelDF, CLng(Left(apstrSysDate,4)), _
			                      apstrMinFromYear, 10, 100, "対象From")%>
		</td>
<%' 店舗選択(FCｼﾞｰ・ｻﾞｰ時のみ %>
<%	If apintFcKbn = 1 or apintFcKbn = 2 Then %>
		<td class="cell_header_search TenpoSearchAreaOpener" rowspan="<%=xTenpoRowSpan%>">店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
			 class="img_button" width="20px" height="20px">
		</td>
		<td class="cell_field" rowspan="<%=xTenpoRowSpan%>">
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
			<select class="sel_100per" id="idTenpoSelector" name="selTenpoList" multiple size="7" style="display:none;"></select>
		</td>
<%	End If %>
	</tr>
<%' 対象期間(TO) %>
	<tr>
		<td class="cell_field">
			<%Call csDateToHtml(apstrSelNenT, apstrSelGetuYT, apstrSelGetuMT, apstrSelYT, _
			                    apstrSelMT, apstrSelDT, CLng(Left(apstrSysDate,4)), _
			                    apstrMinFromYear, 10, 100, "対象To")%>
		</td>
	</tr>

<%' 出力順 %>
	<tr>
		<td class="common_search_cell_header">出力順</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% If apstrSort = 1 Then %> checked <% End If %>>
			<label for="rdoSort_1">昇順</label>
			<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apstrSort = 2 Then %> checked <% End If %>>
			<label for="rdoSort_2">降順</label>
		</td>
	</tr>

<%' 出力区分 %>
<%	If apblnFcTenpoDisplay Then%>
	<tr>
		<td class="common_search_cell_header">出力区分</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoFcChokuei" id="rdoFcChokuei_1" <% If apstrFcChokuei = 1 Then %> checked <% End If %>>
			<label for="rdoFcChokuei_1">直営／ＦＣ別</label>
			<input type="radio" value="2" name="rdoFcChokuei" id="rdoFcChokuei_2" <% If apstrFcChokuei = 2 Then %> checked <% End If %>>
			<label for="rdoFcChokuei_2">店舗別</label>
		</td>
	</tr>
<%	End If%>

<%' 出力内容 %>
	<tr> 
		<td class="common_search_cell_header">出力内容</td>
		<td class="cell_field" nowrap>
			<div id="divShuturyoku_Tenpo">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0" <% If apstrShuturyoku = 0 Then %> checked <% End If %>>
			<label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1" <% If apstrShuturyoku = 1 Then %> checked <% End If %>>
			<label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" <% If apstrShuturyoku = 2 Then %> checked <% End If %>>
			<label for="rdoShuturyoku_2">店舗明細＋総合計</label>
			</div>
			<div id="divShuturyoku_FcChokuei" class="nodisp">
			<input type="radio" value="0" name="rdoShuturyoku_Fc" id="rdoShuturyoku_Fc0" <% If apstrShuturyoku_Fc = 0 Then %> checked <% End If %>>
			<label for="rdoShuturyoku_Fc0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku_Fc" id="rdoShuturyoku_Fc1" <% If apstrShuturyoku_Fc = 1 Then %> checked <% End If %>>
			<label for="rdoShuturyoku_Fc1">合計のみ</label>
			</div>
		</td>

	</tr>
	</table>
</td></tr>
<tr><td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If    
%>
<%' ﾘｾｯﾄﾎﾞﾀﾝ %>
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		 onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
		</td></tr>
	</table>
</td></tr>
</table>
<%	'共通hidden作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub
%>

<%
Sub asMakeSearchHTMLForTenpo()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTMLForTenpo() 
'*  機能概要　: HTML文作成(店舗ログイン時)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成  by 池松
'*            : Rev 15.6.4 <colgroup>廃止 by 田中
'************************************************************************
Dim xTenpoIdx
	
	'検索条件を設定
	Call asSetSearchItem()
	
	'ログイン店舗のインデックスを取得
	xTenpoIdx = cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)
%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPgId%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	    <tr>
<!-- 対象期間(年度/月度/日) -->
		  <td width="85px" class="common_search_cell_header" rowspan="4">対象期間</td>
	<!-- 検索条件 -->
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
<!-- 対象期間(単日/範囲) -->
		  <td class="cell_field">
		    <%  if apstrShitei = "" then
					Call csDateKikanHtml(2) 
				else
					Call csDateKikanHtml(CLng(apstrShitei))
				end if 
			%>
		  </td>
	    </tr>
	    
<!-- 対象期間(FROM) -->
		<tr>
		  <td class="cell_field">
		    <%Call csDateFromHtml(apstrSelNenF, apstrSelGetuYF, apstrSelGetuMF, _
					              apstrSelYF, apstrSelMF, apstrSelDF, CLng(Left(apstrSysDate,4)), _
					              CLng(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象From")%>
		  </td>
		</tr>
<!-- 対象期間(TO) -->
		<tr>
		  <td class="cell_field">
		    <%Call csDateToHtml(apstrSelNenT, apstrSelGetuYT, apstrSelGetuMT, apstrSelYT, _
		                        apstrSelMT, apstrSelDT, CLng(Left(apstrSysDate,4)), _
		                        CLng(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象To")%>
		  </td>
		</tr>
		
<!-- 出力順 -->
		<tr>
		  <td class="common_search_cell_header">出力順</td>
		  <td class="cell_field">
			<input type="radio" value="1" name="rdoSort" id="rdoSort_1" checked>
			  <label for="rdoSort_1">昇順</label>
			<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% if apstrSort = 2 then %> checked <% end if %>>
			  <label for="rdoSort_2">降順</label>
		  </td>
		</tr>
<!-- ランク選択 -->
		<tr>
		  <td class="common_search_cell_header">ランク選択</td>
		  <td class="cell_field">
			<select size="1" name="selRankList" style="WIDTH:80px">
				<option value="NOSELECT" selected>選択なし</option>
			    <option value="A" <% if apstrRank = "A" then %> selected <% end if %>>A</option>
			    <option value="B" <% if apstrRank = "B" then %> selected <% end if %>>B</option>
			    <option value="C" <% if apstrRank = "C" then %> selected <% end if %>>C</option>
			    <option value="D" <% if apstrRank = "D" then %> selected <% end if %>>D</option>
			</select>
		  </td>
		</tr>
	</table>
  </td></tr>
  <tr><td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If    
%>	
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
		</td></tr>
	</table>
  </td></tr>
  </table>
	
<!-- 店舗ログイン時のみ必要隠し項目 -->
		<input type="hidden" name="selKigyo" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="selTenpoList" value="<%= xTenpoIdx%>">	
    
<%  '共通hidden作成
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
'*  更新履歴  : Rev 11.6.17 新規作成  by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*  　　　　  : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
%>
<%' 隠し項目群 %>
		<input type="hidden" name="hidTenpoKbn" value="<%=apintKBN%>">
<%' 検索条件Cookie保存用hidden %>
		<input type="hidden" name="hidSelKigyo"           value="<%=apstrSelKigyo%>">
		<input type="hidden" name="hidSelRank"            value="<%=apstrRank%>">
		<input type="hidden" name="hidSelTenpo"           value="<%=apstrTenpoInit%>">
		<input type="hidden" name="hidSelFcKigyo"         value="<%=apstrFcOwnerInit%>">
		<input type="hidden" name="hidSelYF"              value="<%=apstrSelYF%>">
		<input type="hidden" name="hidSelMF"              value="<%=apstrSelMF%>">
		<input type="hidden" name="hidSelDF"              value="<%=apstrSelDF%>">
		<input type="hidden" name="hidSelYT"              value="<%=apstrSelYT%>">
		<input type="hidden" name="hidSelMT"              value="<%=apstrSelMT%>">
		<input type="hidden" name="hidSelDT"              value="<%=apstrSelDT%>">
		<input type="hidden" name="hidSelMeisaiTenpoCd"   value="<%=apstrTenpo%>">
		<input type="hidden" name="hidSelMeisaiKigyoCd"   value="<%=apstrKigyo%>">
		<input type="hidden" name="hidSelMeisaiFcKigyoCd" value="<%=apstrFcKigyo%>">
		<input type="hidden" name="hidRdoJyoken"          value="<%=apstrKikan%>">
		<input type="hidden" name="hidRdoKikan"           value="<%=apstrShitei%>">
		<input type="hidden" name="hidRdoSort"            value="<%=apstrSort%>">
		<input type="hidden" name="hidRdoFcChokuei"       value="<%=apstrFcChokuei%>">
		<input type="hidden" name="hidRdoShuturyoku"      value="<%=apstrShuturyoku%>">
		<input type="hidden" name="hidRdoShuturyoku_Fc"   value="<%=apstrShuturyoku_Fc%>">

<%' 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
		<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
<%' カレンダーレイヤー用hidden項目%>
		<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">
<%' 対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用 %>
	<%' FROM初期値 %>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%=apstrDefYear%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<%=Left(apstrDefDay, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%=apstrMinFromYear%>">
	<%' TO初期値 %>
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"     value="<%=apstrDefYear%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"     value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To"   value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_To"       value="<%=Left(apstrDefDay, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<%=apstrMinFromYear%>">
<%' PDF帳票設定用 %>
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<%'参照期間取得を複数回行わないように制御する隠し項目 %>
	<input type="hidden" id="idSanshoSel"   value="">

<%	'画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()

End Sub 
%>

<%
Sub asEditError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError() 
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: xErrCd :情報CD
'*  備考　　　:
'*  更新履歴  : Rev 11.6.17 新規作成  by 池松
'************************************************************************
Dim xErrMsg

	Select Case xErrCd
		Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
			xErrMsg = MSG_INF009
		Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		Case 3
		'「メニュー部門マスタに必要なデータが存在しませんでした」
			xErrMsg = Replace(MSG_INF006,"{0}","メニュー部門マスタ")
		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007
		Case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrMsg = MSG_ERR001
	End Select
%>
<table align="center" height="100px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xErrMsg %></span>
		</td>
	</tr>
</table>
<%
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