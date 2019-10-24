<!-- kensaku.asp Rev 11.7.5 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　      : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'************************************************************************
' 変数宣言
'************************************************************************
Dim apstrUserID					'ﾕｰｻﾞｰID
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apintScreenId				'呼出元判別用CD(0:tar040 1:tar041 2:tar042 3:tar043)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar040:通常 tar041:FCｼﾞｰ tar042:FCｻﾞｰ tar043:SVR)

Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrMonth					'対象月度
Dim apintTenpoKbn				'店舗区分(0：店舗 1:本部)

'企業設定値
Dim apstrKitenbi				'基点日
Dim apstrDefYear				'初期表示年度
Dim apstrDefMonth				'初期表示年月度
Dim apstrDefDay					'初期表示年月日

'対象期間ﾗｼﾞｵﾎﾞﾀﾝ選択値
Dim apstrJoken					'年度/月度/日
Dim apstrKikan					'単日/範囲

'-----画面遷移用-----------------------------------------
Dim apintBackFlg
Dim apstrBackURL
Dim apstrSeniMotURL
Dim apintDispCount				'画面表示の遷移回数カウント用
Dim apintCookieCount			'保存cookie特定用

'検索条件引継ぎ
Dim apstrRdoSort
Dim apstrRdoGraph
Dim apstrRdoOutputGraph
Dim apstrRdoOutputContent
Dim apstrSelNenF
Dim apstrSelGetuYF
Dim apstrSelGetuMF
Dim apstrSelHiYF
Dim apstrSelHiMF
Dim apstrSelHiDF
Dim apstrSelNenT
Dim apstrSelGetuYT
Dim apstrSelGetuMT
Dim apstrSelHiYT
Dim apstrSelHiMT
Dim apstrSelHiDT
Dim apstrTenpo					'抽出対象店舗CD
Dim apstrKigyo                  '抽出対象企業CD
Dim apstrTenpoInit
Dim apstrSelKigyo

Dim apstrNextSearchExecuteFlg	'次画面での検索実行ﾌﾗｸﾞ
'-----画面遷移用-----------------------------------------
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	
	aplngKigyoCd		= Session("wk_ComCD")
	aplngTenpoCd		= Session("wk_BrcCD")
	apintScreenId		= Cint(Right(SESSION("PROCID"),1))
	apstrPrcID		    = LCase(SESSION("PROCID"))
	apstrUserID			= Session("LogonId")
	apstrBackURL		= "../" & apstrPrcID & "/default.asp"

	apstrSysDate		= Left(cfSetDatetime(),10)
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(SQL_NG, 0)
		Exit Sub
	End If

	'画面表示日付を取得
	If Not afGetHiduke() Then Exit Sub
	
	'店舗区分を判定
	if Cstr(Session("wk_ComType")) = "4" then
		apintTenpoKbn = 0
	else
		apintTenpoKbn = 1
	end if

	if apintTenpoKbn = 1 then
		'店舗リスト用ワーク作成
		If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
			Call asEditError(SQL_NG, 0)
			Exit Sub	
		End If
	
		'店舗リストの存在チェック
		If Not cfIsExsistTenpoList(apintScreenId, aplngKigyoCd, apstrUserID, 0, apstrKitenbi, False) Then
			Call asEditError(SQL_NG, 0)
			Exit Sub	
		End If
	end if

	'DB接続解除
	Call cfCloseDatabase()
	
	'HTML作成
	call asMakeHTML_Kensaku

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  版数        : 001
'*  機能概要    : 月度開始日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xintKensu				'件数
	Dim xstrSql					'SQL文字列
	Dim xarrTempTbl()			'決算ﾃﾞｰﾀ
	Dim xstrKessanM				'決算月
	Dim xstrKessanD				'決算日
	Dim xintGetsudo				'対象月度
	Dim xintNendoFlg			'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim xintDefDay				'初期日付
	Dim xTemp					'月度終了日

	afGetHiduke = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xstrSql = ""
	xstrSql = xstrSql & " SELECT M_企業.決算月,"
	xstrSql = xstrSql & "        M_企業.決算日,"
	xstrSql = xstrSql & "        M_企業.年度ﾌﾗｸﾞ,"
	xstrSql = xstrSql & "        M_企業.月度ﾌﾗｸﾞ"
	If apintTenpoKbn = 1 Then
		xstrSql = xstrSql & "   ,ISNULL(M_企業修正.売上初期日付, 0)"
	Else
		xstrSql = xstrSql & "   ,ISNULL(M_企業修正.店舗売上初期日付, 0)"
	End If
	xstrSql = xstrSql & " FROM   M_企業"
	xstrSql = xstrSql & " LEFT JOIN"
	xstrSql = xstrSql & "        M_企業修正"
	xstrSql = xstrSql & "   ON   M_企業.企業CD = M_企業修正.企業CD"
	xstrSql = xstrSql & " WHERE  M_企業.企業CD = " & aplngKigyoCd


	Select Case cfMkArraySearchData(xstrSql,xintKensu,xarrTempTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xstrSql, "Error",Session("PROCID"))
		Call asEditError(1, 0)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Call asEditError(SQL_DATA_NONE, 0)
		exit function
	case SQL_SUCCESS
	end select
		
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

	afGetHiduke = true

End function
%>

<%
Sub asMakeHTML_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakeHTML_Kensaku() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>
<%

Dim xintYearRangeFrom		'年表示範囲(From)
Dim xintYearRangeTo			'年表示範囲(To)
Dim apintIndex
Dim xstrDiv
Dim xDefaultGraphPage		'グラフ表示の1頁の列(デフォルト：40列)


	'売り上げ用のJavaScript関数読み込み
	Call csIncludeCommonJavascript_Ta()
	'店舗セレクトボックス使用JavaScript関数読み込み
	Call csIncludeTenpoSelectHeader()
	'店舗検索レイヤー使用JavaScript関数読み込み
	Call csIncludeTenpoSearchHeader()
	'企業セレクトボックス使用JavaScript関数読み込み
	Call csIncludeKigyoSelectHeader()
	'個別JavaScript読み込み
	Call asCreateJavascript_kensaku

	xintYearRangeFrom = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = cint(left(apstrSysDate,4))

	'本部の場合
	If apintTenpoKbn = 1 Then
		xstrDiv = "width:872px;height:250px;"
	else
		xstrDiv = "width:872px;height:250px;"
	end if

	'検索条件を設定
	Call asSetSearchItem()	

	If apstrJoken = 2 and xintYearRangeTo < Cint(apstrSelGetuYT) Then

%>
		<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">
			<tr valign="center">
				<td nowrap align="center">
					<span style="color: red; font-weight: bold;"><% = MSG_ERR020 %></span>
				</td>
			</tr>
		</table>
		</div>
		<form name="frmKensaku">
			<input type="hidden" name="hidNextSearchExecuteFlg" value="">
			<input type="hidden" name="hidStartMode" value="<% = Request("hidStartMode") %>">
<%
			Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,"",apstrBackURL,apstrSeniMotURL,apstrNextSearchExecuteFlg) 
%>
		</form>
		<script Language="JavaScript">
		$(function () {
		    $("#imgSearch").hide();
		    $("#imgPreview").hide();
		    $("#imgGraph").hide();
		    $("#imgPdfBase").hide();
		    $("#idSearchLayer").hide();
		})
		</script>
<%
		Exit Sub
	End If
%>

<form method="POST" name="frmKensaku" id="idFrmKensaku" action="../tar04<%=apintScreenId%>/default.asp" onsubmit="return false" target="_self" >

<!--検索条件ヘッダ-->
<div class="divKensakuFrame">
<table width="100%">
<tr><td>

	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<colgroup>
			<col width="90px" />
			<col width="350px" />
			<col width="120px" />
			<col />
		</colgroup>
		<tr>
<!-- 検索条件 -->
			<td class="common_search_cell_header">出力順</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSort" id="rdoSort_1" checked>
				  <label for="rdoSort_1">コード順</label>
				<input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% if apstrRdoSort = 2 then %> checked <% end if %>>
				  <label for="rdoSort_2">数量順</label>
				<input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% if apstrRdoSort = 3 then %> checked <% end if %>>
				  <label for="rdoSort_3">金額順</label>
				<input type="radio" value="4" name="rdoSort" id="rdoSort_4" <% if apstrRdoSort = 4 then %> checked <% end if %>>
				  <label for="rdoSort_4">粗利順</label>
			</td>
<%
	call asMakeHTML_Kigyo 

	'ｼﾞｰ・ｻﾞｰ以外はここに店舗を表示する
	If (apintScreenId = 0 Or apintScreenId = 3) Then
		call asMakeHTML_Tenpo(5,10)
	End If
%>
		</tr>
	    <tr>
<!-- 対象期間 -->
			<td class="common_search_cell_header" rowspan="4">対象期間</td>
			<td class="cell_field">
			  <%  Call csDateJyokenHtml(cint(apstrJoken))	%>
			</td>
<%
	'ｼﾞｰ・ｻﾞｰの場合はここに店舗を表示する
	If (apintScreenId = 1 Or apintScreenId = 2) Then
		call asMakeHTML_Tenpo(4,9)
	End If
%>
		</tr>
	    <tr>
			<td class="cell_field">
			<%  Call csDateKikanHtml(cint(apstrKikan)) %>
			</td>
	    </tr>
	    <tr>
			<td class="cell_field cell_select_field">
			<%
			'期間Fromセレクトボックス
			Call csDateFromHtml(apstrSelNenF, _
								apstrSelGetuYF, apstrSelGetuMF, _
								apstrSelHiYF, apstrSelHiMF, apstrSelHiDF, _
								xintYearRangeTo, xintYearRangeFrom, 200, 100, "対象From")
			%>
			</td>
	    <tr>
			<td class="cell_field cell_select_field">
			<%
			'期間Toセレクトボックス
			Call csDateToHtml(apstrSelNenT, _
							  apstrSelGetuYT, apstrSelGetuMT, _
							  apstrSelHiYT, apstrSelHiMT, apstrSelHiDT, _
							  xintYearRangeTo, xintYearRangeFrom, 200, 100, "対象To")
			%>
			</td>
	    </tr>
		<tr>
<!-- ｸﾞﾗﾌ表示 -->
			<td class="common_search_cell_header">グラフ表示</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoGraph" id="rdoGraph_1" <% if apstrRdoGraph = 1 then %> checked <% end if %>>
				  <label for="rdoGraph_1">金額</label>
				<input type="radio" value="2" name="rdoGraph" id="rdoGraph_2" <% if apstrRdoGraph = 2 then %> checked <% end if %>>
				  <label for="rdoGraph_2">原価</label>
				<input type="radio" value="3" name="rdoGraph" id="rdoGraph_3" <% if apstrRdoGraph = 3 then %> checked <% end if %>>
				  <label for="rdoGraph_3">粗利</label>
				 &nbsp;&nbsp;&nbsp;※実数グラフでのみ有効<br>
				1頁
				<select size="1" name="selGraphPageList" style="WIDTH:50px">
					<%  for apintIndex = 1 to 40 
							xDefaultGraphPage = ""
							if apintIndex = 40 then
								xDefaultGraphPage = "SELECTED"
							end if
					%>
						<option value="<% = apintIndex %>" <%=xDefaultGraphPage%>><%=apintIndex%></option>
					<%	next %>	
				</select>
				列
			</td>
<%
	'店舗
	If apintTenpoKbn = 0 Then
%>
		<tr>
			<td class="common_search_cell_header">グラフ出力</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoOutputGraph" id="rdoOutputGraph_1" <% if apstrRdoOutputGraph = 1 then %> checked <% end if %>>
				  <label for="rdoOutputGraph_1">実数グラフ</label>
				<input type="radio" value="2" name="rdoOutputGraph" id="rdoOutputGraph_2" <% if apstrRdoOutputGraph = 2 then %> checked <% end if %>>
				  <label for="rdoOutputGraph_2">構成比グラフ</label>
			</td>
		</tr>
<%
	Else
%>
<!-- ｸﾞﾗﾌ出力 -->
			<td class="common_search_cell_header">グラフ出力</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoOutputGraph" id="rdoOutputGraph_1" <% if apstrRdoOutputGraph = 1 then %> checked <% end if %>>
				  <label for="rdoOutputGraph_1">実数グラフ</label>
				<input type="radio" value="2" name="rdoOutputGraph" id="rdoOutputGraph_2" <% if apstrRdoOutputGraph = 2 then %> checked <% end if %>>
				  <label for="rdoOutputGraph_2">構成比グラフ</label>
			</td>
		</tr>
		<tr>
<!-- 出力内容 -->
			<td class="common_search_cell_header">出力内容</td>
			<td class="cell_field" colspan="3">
				<input type="radio" value="0" name="rdoOutputContent" id="rdoOutputContent_1" <% if apstrRdoOutputContent = 0 then %> checked <% end if %>>
				  <label for="rdoOutputContent_1">店舗明細</label>
				<input type="radio" value="1" name="rdoOutputContent" id="rdoOutputContent_2" <% if apstrRdoOutputContent = 1 then %> checked <% end if %>>
				  <label for="rdoOutputContent_2">総合計</label>
				<input type="radio" value="2" name="rdoOutputContent" id="rdoOutputContent_3" <% if apstrRdoOutputContent = 2 then %> checked <% end if %>>
				  <label for="rdoOutputContent_3">店舗明細＋総合計</label>
			</td>
		</tr>
<%
	End If
%>
	</table>

</td></tr>
<tr><td>

<!-- リセットボタン -->
	<table width="100%">
		<tr>
			<td>
		<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
		 onclick="frmKensaku.reset();asjLoadCookie('<%=apintTenpoKbn%>');cfInitDateSelect();">
			</td>
		</tr>
	</table>

</td></tr>
</table>

</div>
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidKitenbi" value="<%=apstrKitenbi%>">
<!-- 共通セレクトボックス用 -->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserID%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
　  <input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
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
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidRdoDateJyoken" value="<%=apstrJoken%>">
	<input type="hidden" name="hidRdoDateKikan" value="<%=apstrKikan%>">
	<input type="hidden" name="hidRdoSort" value="<%=apstrRdoSort%>">
	<input type="hidden" name="hidRdoGraph" value="<%=apstrRdoGraph%>">
	<input type="hidden" name="hidRdoOutputGraph" value="<%=apstrRdoOutputGraph%>">
	<input type="hidden" name="hidRdoOutputContent" value="<%=apstrRdoOutputContent%>">
	<input type="hidden" name="hidSelMeisaiTenpoCd" value="<%=apstrTenpo%>">
	<input type="hidden" name="hidSelMeisaiKigyoCd" value="<%=apstrKigyo%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrSelHiYF%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrSelHiMF%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrSelHiDF%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrSelHiYT%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrSelHiMT%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrSelHiDT%>">
	<input type="hidden" name="hidSelKigyo" value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidNextSearchExecuteFlg" value="<%=apstrNextSearchExecuteFlg%>">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,"",apstrBackURL,apstrSeniMotURL,apstrNextSearchExecuteFlg) 
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>
    
    
   	<input type="hidden" id="hidTaishoubi" value="">

</form>

<%
	'店舗検索レイヤー使用
	Call csCreateTenpoSearchHtml()


	'遷移してきた場合は、初期設定値のロードを行わない
	If request("hidDispCount") = "" Then
%>
	<script Language="JavaScript">
	<!--
		asjLoadCookie('<%=apintTenpoKbn%>');
	-->
	</script>
<%
	End If

End Sub
%>

<%
Sub asMakeHTML_Kigyo()
'************************************************************************
'*  関数名      : Sub asMakeHTML_Kigyo() 
'*  版数        : 001
'*  機能概要    : HTML文作成(企業の配置)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************

Dim xKigyoTitle	'企業名ﾀｲﾄﾙ


	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

  If (apintScreenId = 1 Or apintScreenId = 2) Then%>
		<td class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field cell_select_field">
            <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" align="left">
			</select>
		</td>
<%ElseIf Cstr(apintScreenId) = "3" Then%>
		<input type="hidden" name="selKigyoList" value="0">
<%Else%>
		<input type="hidden" name="selKigyoList" value="<%= aplngKigyoCd%>" />
<%End If%>
<%
End Sub
%>

<%
Sub asMakeHTML_Tenpo(xRowSpan,xSize)
'************************************************************************
'*  関数名      : Sub asMakeHTML_Tenpo() 
'*  版数        : 001
'*  機能概要    : HTML文作成(店舗の配置)
'*  引数        : xRowSpan : Rowspan(幅)
'*  　　        : xSize    : SelectBoxのｻｲｽﾞ
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************

'本部
  If apintTenpoKbn = 1 Then
%>
	<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" rowspan="<%=xRowSpan%>">店舗名
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
		<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
		<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
	</td>
	<td class="cell_field cell_select_field" rowspan="<%=xRowSpan%>">
		<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="<%=xSize%>"></select>
	</td>
	<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=apstrTenpoInit%>">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>">
<%End If%>

<%End Sub%>


<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
Dim xKensaku
Dim xBackFlg    '戻り判定ﾌﾗｸﾞ
Dim xBackURL    '戻りURL

	'遷移回数取得
	Call cfMoveCount(apintCookieCount,apintDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookie取得関数の実行
		Call cfGetCookieDdown(apintBackFlg,apintCookieCount,apintDispCount,xKensaku)
		
		xBackURL      = xKensaku("hidSeniMot")		'遷移元URL設定

		apstrJoken    = xKensaku("rdoDateJyoken")	'年/月/日
		apstrKikan    = xKensaku("rdoDateKikan")	'単日/範囲

		apstrSelNenF  = xKensaku("selFromYear")
		apstrSelGetuYF = xKensaku("selFromYear")
		apstrSelGetuMF = xKensaku("selFromMonth")
		apstrSelHiYF  = xKensaku("selFromYear")
		apstrSelHiMF = xKensaku("selFromMonth")
		apstrSelHiDF   = xKensaku("selFromDay")

		If apstrKikan = 2 Then
			apstrSelNenT  = xKensaku("selToYear")
			apstrSelGetuYT = xKensaku("selToYear")
			apstrSelGetuMT = xKensaku("selToMonth")
			apstrSelHiYT  = xKensaku("selToYear")
			apstrSelHiMT = xKensaku("selToMonth")
			apstrSelHiDT   = xKensaku("selToDay")
		End If
		
		'出力順
		if xKensaku("rdoSort") <> "" then
			apstrRdoSort  = xKensaku("rdoSort") 
		else 
			apstrRdoSort  = "3" 
		end if
		
		'グラフ表示
		if xKensaku("rdoGraph") <> "" then
			apstrRdoGraph  = xKensaku("rdoGraph") 
		else 
			apstrRdoGraph  = "1" 
		end if

		'グラフ出力
		if xKensaku("rdoOutputGraph") <> "" then
			apstrRdoOutputGraph  = xKensaku("rdoOutputGraph") 
		else 
			apstrRdoOutputGraph  = "1" 
		end if

		'出力内容
		if xKensaku("rdoShuturyoku") <> "" then
			apstrRdoOutputContent  = xKensaku("rdoShuturyoku") 
		else 
			apstrRdoOutputContent  = "2" 
		end if
		
		'選択企業CD
		if xKensaku("KigyoCd") <> "" then
			apstrSelKigyo = xKensaku("KigyoCd")
		end if

		'本部ログイン時のみ設定
		if apintTenpoKbn = 1 then
			apstrTenpoInit  = xKensaku("TenpoCd")  '店舗ﾘｽﾄ
			if apstrTenpoInit = "" then
				apstrTenpoInit = "0"
			end if
		end if
		
		'抽出対象店舗CD
		if xKensaku("MeisaiselTenpo") <> "" then
			apstrTenpo = xKensaku("MeisaiselTenpo")
		end if
		
        '抽出対象企業CD
		if xKensaku("MeisaiselKigyo") <> "" then
			apstrKigyo = xKensaku("MeisaiselKigyo")
		end if

		'次画面での検索実行ﾌﾗｸﾞ
		if xKensaku("nextSearchExecuteFlg") <> "" then
			apstrNextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")
		else
			apstrNextSearchExecuteFlg = ""
		end if
		

	end if
	
	'初期値設定
	if apstrJoken = "" then apstrJoken = "3" end if
	if apstrKikan = "" then	apstrKikan = "2" end if

	If apstrSelNenF = ""   Then apstrSelNenF = apstrDefYear End If
	If apstrSelGetuYF = "" Then apstrSelGetuYF = DatePart("yyyy", apstrDefMonth) End If
	If apstrSelGetuMF = "" Then apstrSelGetuMF =  Right("0" & DatePart("m", apstrDefMonth),2) End If
	If apstrSelHiYF = ""   Then apstrSelHiYF = DatePart("yyyy", apstrDefDay) End If
	If apstrSelHiMF = ""   Then apstrSelHiMF = Right("0" & DatePart("m", apstrDefDay),2) End If
	If apstrSelHiDF = ""   Then apstrSelHiDF = Right("0" & DatePart("d", apstrDefDay),2) End If
	If apstrSelNenT = ""   Then apstrSelNenT = apstrDefYear End If
	If apstrSelGetuYT = "" Then apstrSelGetuYT = DatePart("yyyy", apstrDefMonth) End If
	If apstrSelGetuMT = "" Then apstrSelGetuMT =  Right("0" & DatePart("m", apstrDefMonth),2) End If
	If apstrSelHiYT = ""   Then apstrSelHiYT = DatePart("yyyy", apstrDefDay) End If
	If apstrSelHiMT = ""   Then apstrSelHiMT = Right("0" & DatePart("m", apstrDefDay),2) End If
	If apstrSelHiDT = ""   Then apstrSelHiDT = Right("0" & DatePart("d", apstrDefDay),2) End If

	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotURL)

End Sub
%>
