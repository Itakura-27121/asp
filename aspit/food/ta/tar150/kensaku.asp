<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.7.14 新規作成 by 池松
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
Dim apintSort               '出力順
Dim apintShuturyoku         '出力内容(店舗明細/総合計のみ/店明細+総合計)
Dim apstrKigyoInit          '企業選択初期値
Dim apstrTenpoInit			'店舗選択初期値
Dim apstrKigyoCd            '企業CD(明細表示店舗特定用)
Dim apstrTenpoCd			'店舗CD(明細表示店舗特定用)
Dim apstrNendo              '年度(ｾﾚｸﾄﾎﾞｯｸｽ範囲指定用)

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount		'Cookieｶｳﾝﾄ
Dim apstrDispCount			'画面遷移回数
Dim apstrSeniMotoURL		'遷移元URL
Dim apintKensakuFlg			'次画面検索ﾌﾗｸﾞ
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.7.14 新規作成  by 池松
'************************************************************************

	'HTML作成
	If CInt(apintKbn) = 1 Then
		'本部ログイン時
		Call asMakeSearchHTML
	Else
		'店舗ログイン時
		Call asMakeSearchHTMLForTenpo
	End If
End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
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
	apstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =	   "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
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
		exit function
	Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	apstrKessanD = right("00" & xData(1,0),2) '決算日
	apstrKessanM = right("00" & xData(0,0),2) '決算月
	xNendoFlg = cint(xData(2,0))			  '年度ﾌﾗｸﾞ
	apintGetudoFlg = cint(xData(3,0))		  '月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,xGetudo)
	'年度を検索
	Call csGetGetudoDate(xGetudo,apstrKessanD,apintGetudoFlg,apstrKitenbi,xTo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(xGetudo,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	If apintKbn = "1" Then
		xCol = 4
	Else
		xCol = 5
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

	afGetHiduke = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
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
		
		xBackURL = xArr("hidSeniMot")           '遷移元URL
		apintJyoken  = xArr("rdoDateJyoken")	'年/月/日
		apintKikan   = xArr("rdoDateKikan")		'単日/範囲
		
		apstrFromNenY = xArr("selFromYear")
		apstrFromGetuY  = xArr("selFromYear")
		apstrFromGetuM  = xArr("selFromMonth")
		apstrFromYear  = xArr("selFromYear")
		apstrFromMonth  = xArr("selFromMonth")
		apstrFromDay  = xArr("selFromDay")
		
		If apintKikan = 2 Then
			apstrToGetuY  = xArr("selToYear")
			apstrToGetuM  = xArr("selToMonth")
			apstrToNenY  = xArr("selToYear")
			apstrToYear  = xArr("selToYear")
			apstrToMonth  = xArr("selToMonth")
			apstrToDay  = xArr("selToDay")
		End If

		apintSort = xArr("rdoSortOrder")         '出力順
		apintShuturyoku = xArr("rdoShuturyoku")  '出力内容
		apstrTenpoInit = xArr("TenpoCd")	     '店舗ﾘｽﾄ選択値
		apstrKigyoInit = xArr("KigyoCd")         '選択企業CD
		apstrKigyoCd = xArr("MeisaiselKigyo")    '抽出対象企業CD
		apstrTenpoCd = xArr("MeisaiselTenpo")    '抽出対象店舗CD
		apintKensakuFlg = xArr("nextSearchExecuteFlg") '検索ﾌﾗｸﾞ
	End If
	
	'設定値が空の場合、初期値を設定
	If apintJyoken = ""		Then apintJyoken = 3		   End If '日度
	If apintKikan = ""		Then apintKikan = 2			   End If '範囲
	If apintSort = ""       Then apintSort = 1             End If 'ソート順
	If apintShuturyoku = "" Then apintShuturyoku = 2       End If '出力内容
	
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
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************

Dim xMultipleSize
Dim xRowSpan
Dim xKigyoTitle

	xMultipleSize = 10
	xRowSpan = 6
	
	If apintFcKbn = 1 or apintFcKbn = 2 Then
		'ジー・ザーログイン時
		xMultipleSize = 8
		xRowSpan = 5
	End If
	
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
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	  <colgroup>
	    <col width="110px"  />
	    <col width="320px" />
	    <col width="90px"  />
	    <col />
	  </colgroup>
	  <tr>
    <!-- 対象期間(年度/月度/日) -->
		<td class="common_search_cell_header" rowspan="4">対象期間</td>
    <!-- 検索条件 -->
		<td class="cell_field">
<%		  If apintJyoken = "" Then 
		      Call csDateJyokenHtml(3)
		  Else
			  Call csDateJyokenHtml(Cint(apintJyoken))
		  End if
%>
		</td>
<% If apintFcKbn = 1 or apintFcKbn = 2 Then %>
    <!-- 企業名 -->
		<td class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field">
		  <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrKigyoInit%>">
	      <select id="idKigyoSelector" name='selKigyoList' class='sel_100per' style="display:none;"></select>
		</td>
<% Else %>
	<!-- 店舗名 -->
		<td class="cell_header_search TenpoSearchAreaOpener" rowspan="<%=xRowSpan%>">店舗名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
			   class="img_button" width="20px" height="20px">
		</td>
		<td class="cell_field" rowspan="<%=xRowSpan%>">
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
	        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' 
			        multiple size='<%=xMultipleSize%>' style="display:none;"></select>
<%      If apintFcKbn = 0 Then %>
			<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
<%      Else %>
			<input type="hidden" name="selKigyoList" value="0">
<%      End If %>
		</td>
	  </tr>
<% End If %>
	<!-- 対象期間(単日/範囲) -->
	  <tr>
		<td class="cell_field">
<%		  If apintKikan = "" Then
		      Call csDateKikanHtml(2) 
		  Else
			  Call csDateKikanHtml(Cint(apintKikan))
		  End If 
%>
        </td>
<% If apintFcKbn = 1 or apintFcKbn = 2 Then %>
	<!-- 店舗名(ｼﾞｰザーログイン時) -->
		<td class="cell_header_search TenpoSearchAreaOpener" rowspan="<%=xRowSpan%>">店舗名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
			   class="img_button" width="20px" height="20px">
		</td>
		<td class="cell_field" rowspan="<%=xRowSpan%>">
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
	        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' 
			        multiple size='<%=xMultipleSize%>' style="display:none;"></select>
		</td>
<% End If %>
	  </tr>
	<!-- 対象期間(FROM) -->
	  <tr>
	    <td class="cell_field">
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象From")%>
		</td>
	  </tr>
	<!-- 対象期間(TO) -->
	  <tr>
	    <td class="cell_field">
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								  apstrToYear, apstrToMonth, apstrToDay, _
								  CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象To")%>
		</td>
	  </tr>
	<!-- 出力順 -->
	  <tr>
	    <td class="common_search_cell_header">出力順</td>
	    <td class="cell_field">
		  <input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% If apintSort = 1 Then %> checked <% End If %>>
		    <label for="rdoSort_1">コード順</label>
		  <input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apintSort = 2 Then %> checked <% End If %>>
		    <label for="rdoSort_2">組数順</label>
	      <input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% If apintSort = 3 Then %> checked <% End If %>>
	        <label for="rdoSort_3">客数順</label>
	      <input type="radio" value="4" name="rdoSort" id="rdoSort_4" <% If apintSort = 4 Then %> checked <% End If %>>
	        <label for="rdoSort_4">金額順</label>
	    </td>
	  </tr>
	<!-- 出力内容 -->
	  <tr>
	    <td class="common_search_cell_header">出力内容</td>
	    <td class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0" <% if apintShuturyoku = 0 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1" <% if apintShuturyoku = 1 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" <% if apintShuturyoku = 2 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
	  </tr>
	</table>
</td></tr>
<tr><td>

<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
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
Sub asMakeSearchHTMLForTenpo()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTMLForTenpo() 
'*  機能概要　: HTML文作成(店舗ログイン用)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************

	'検索条件を設定
	Call asSetSearchItem()
%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	  <colgroup>
	    <col width="110px"  />
	    <col />
	  </colgroup>
	  <tr>
    <!-- 対象期間(年度/月度/日) -->
		<td class="common_search_cell_header" rowspan="4">対象期間</td>
    <!-- 検索条件 -->
		<td class="cell_field">
<%		  If apintJyoken = "" Then 
		      Call csDateJyokenHtml(3)
		  Else
			  Call csDateJyokenHtml(Cint(apintJyoken))
		  End if
%>
		</td>
	  </tr>
	<!-- 対象期間(単日/範囲) -->
	  <tr>
		<td class="cell_field">
<%		  If apintKikan = "" Then
		      Call csDateKikanHtml(2) 
		  Else
			  Call csDateKikanHtml(Cint(apintKikan))
		  End If 
%>
        </td>
	  </tr>
	<!-- 対象期間(FROM) -->
	  <tr>
	    <td class="cell_field">
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象From")%>
		</td>
	  </tr>
	<!-- 対象期間(TO) -->
	  <tr>
	    <td class="cell_field">
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								  apstrToYear, apstrToMonth, apstrToDay, _
								  CInt(Left(apstrSysDate,4)), CInt(Left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象To")%>
		</td>
	  </tr>
	<!-- 出力順 -->
	  <tr>
	    <td class="common_search_cell_header">出力順</td>
	    <td class="cell_field">
		  <input type="radio" value="1" name="rdoSort" id="rdoSort_1" checked>
		    <label for="rdoSort_1">コード順</label>
		  <input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apintSort = 2 Then %> checked <% End If %>>
		    <label for="rdoSort_2">組数順</label>
	      <input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% If apintSort = 3 Then %> checked <% End If %>>
	        <label for="rdoSort_3">客数順</label>
	      <input type="radio" value="4" name="rdoSort" id="rdoSort_4" <% If apintSort = 4 Then %> checked <% End If %>>
	        <label for="rdoSort_4">金額順</label>
	    </td>
	  </tr>
	</table>
  </td></tr>
  <tr><td>
  
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
		</td></tr>
	</table>
  </td></tr>
  </table>
  
<!-- 店舗ﾛｸﾞｲﾝ時必要隠し項目 -->
	<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
	<input type="hidden" name="selTenpoList" 
		   value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">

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
'*  機能概要　: HTML文作成(本部・店舗共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
%>
	<input type="hidden" name="hidTenpoKbn" value="<% = apintKbn %>">
<!-- Cookie保存用検索項目 -->
	<input type="hidden" name="hidRdoJyoken" value="<%=apintJyoken%>">
	<input type="hidden" name="hidRdoKikan" value="<%=apintKikan%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrFromYear%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrFromMonth%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrFromDay%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrToYear%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrToMonth%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrToDay%>">
	<input type="hidden" name="hidRdoSort" value="<%=apintSort%>">
	<input type="hidden" name="hidRdoShuturyoku" value="<%=apintShuturyoku%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidSelKigyo" value="<%=apstrKigyoInit%>">
	<input type="hidden" name="hidSelKigyoCd" value="<%=apstrKigyoCd%>">
	<input type="hidden" name="hidSelTenpoCd" value="<%=apstrTenpoCd%>">
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay" value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="idFrmKensaku">

<!-- 対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用 -->
	<!-- FROM初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%=apstrDefYear%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=CInt(apstrDefYear) - URIAGE_YEARRANGE_PREV%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=CInt(Left(apstrDefMonth, 4)) - URIAGE_YEARRANGE_PREV%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_From" value="<%=Left(apstrDefDay, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_From" value="<%=CInt(Left(apstrDefDay, 4)) - URIAGE_YEARRANGE_PREV%>">
	<!-- TO初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<%=apstrDefYear%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<%=CInt(apstrDefYear) - URIAGE_YEARRANGE_PREV%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<%=CInt(Left(apstrDefMonth, 4)) - URIAGE_YEARRANGE_PREV%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_To" value="<%=Left(apstrDefDay, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_To" value="<%=CInt(Left(apstrDefDay, 4)) - URIAGE_YEARRANGE_PREV%>">
	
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
'*  関数名      : Sub asEditError
'*  機能概要    : エラー画面を表示
'*  引数        : xErrCd : ｴﾗｰｺｰﾄﾞ(IN)
'*  備考        :
'*  更新履歴    : Rev 11.7.14  新規作成 by 池松
'*              : Rev 16.3.7   エラーメッセージ対応 by 吉村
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
		'「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスクまでご連絡ください。」
		xMsg = MSG_ERR057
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