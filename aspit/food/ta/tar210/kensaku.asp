<!-- kensaku.asp Rev 17.1.13 -->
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
'*  更新履歴　      : Rev 11.7.18 新規作成 by T.Yamamura
'*          　      : Rev.17.1.13 年度表示修正 by 佐藤
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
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
Dim apintScreenId				'呼出元判別用CD(0:tar210 1:tar211 2:tar212 3:tar213)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar210:通常 tar211:FCｼﾞｰ tar212:FCｻﾞｰ tar213:SVR)
Dim apstrDefYM					'初期表示年月(YYYYMM)
Dim apstrGetudo					'今日の年月度(YYYYMM)
Dim apstrKitenbi				'基点日
Dim apstrDefYear				'初期表示年度(YYYY)
Dim apstrSysYear                ''ｼｽﾃﾑ日付年度

Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrShimeStartDate			'月度開始日(売上基本ﾏｽﾀ)
Dim apstrShimeEndDate			'月度終了日(売上基本ﾏｽﾀ)
Dim apstrMonth					'対象月度
Dim apintKigyoKbn				'企業区分
Dim apintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim apstrTenpo					'抽出対象店舗CD
Dim apstrKigyo                  '抽出対象企業CD
Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
Dim apstrKBN			'店舗区分
Dim apblnFlgLinked		'他PGからの遷移フラグ
'店舗選択用データ
Dim apstrTenpoDataTbl()	'店舗保存配列
Dim apstrTenpoDataCnt	'店舗保存配列・件数
Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列

'-----画面遷移用-----------------------------------------
Dim apintBackFlg
Dim apstrBackURL
Dim apstrSeniMotURL
Dim apintDispCount				'画面表示の遷移回数カウント用
Dim apintCookieCount			'保存cookie特定用
Dim apstrNextSearchExecuteFlg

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
Dim apstrTenpoInit
Dim apstrSelKigyo

Dim apstrRdoSortOrder
Dim apstrRdoUriage
Dim apstrRdoDateJyoken
Dim apstrRdoMeisai



%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
	
	aplngKigyoCd		= Session("wk_ComCD")
	aplngTenpoCd		= Session("wk_BrcCD")
	apintKigyoKbn		= Session("wk_ComType")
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

	'tar210ログイン時
	If Cstr(apintScreenId) = 0 Then
		'店舗区分を取得
		If Not afGetTenpoKbn() Then Exit Sub
	Else
		apintTenpoKbn = 1
	End If

	'月度開始日を取得
	If Not afGetGatudo() Then Exit Sub

	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke = False) Then
		Call asEditError(SQL_NG, 0)
		Exit Sub
	End If

	'店舗リスト用ワーク作成
	If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
		Call asEditError(SQL_NG, 0)
		Exit Sub	
	End If
	
	'■店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
		Exit Sub	
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintScreenId, aplngKigyoCd, apstrUserID, 0, apstrShimeStartDate, False) Then
		Call asEditError(2, 0)
		Exit Sub	
	End If

	'DB接続解除
	Call cfCloseDatabase()
	
	'HTML作成
	Call asMakeHTML_Kensaku

End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　  : Function afGetTenpoKbn()
'*  版数　　　  : 001
'*  機能概要　  : 店舗区分取得
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  :
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
Dim xstrSql

	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xstrSql = ""
	xstrSql = xstrSql & " SELECT M_店舗.店舗区分"
	xstrSql = xstrSql & " FROM   M_店舗"
	xstrSql = xstrSql & " WHERE  M_店舗.企業CD = " & aplngKigyoCd
	xstrSql = xstrSql & " AND	 M_店舗.店舗CD = " & aplngTenpoCd

	Select Case cfGetSearchData(xstrSql,apintTenpoKbn,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xstrSql, "Error",SESSION("PROCID"))
			Call asEditError(2, 0)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asEditError(SQL_DATA_NONE, 0)
			Exit Function
	End Select
	
	afGetTenpoKbn = True
	
End Function
%>
<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.18 新規作成 by T.Yamamura
'*          　: Rev.17.1.13 年度表示修正 by 佐藤
'************************************************************************
	Dim xSql			'SQL文字列
	Dim xintKensu		'件数
	Dim xarrData()		'決算ﾃﾞｰﾀ
	Dim xstrKessanD		'決算日
	Dim xstrKessanM		'決算月
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xstrDefDay
    Dim xTemp
	Dim xCol
	Dim xTo
	
	'決算月・決算日を抽出
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,xintKensu,xarrData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar180")
			Call asEditError(SQL_DATA_NONE, 0)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			Call asEditError(SQL_DATA_NONE, 0)
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xstrKessanD = right("00" & xarrData(1,0),2)	'決算日
	xstrKessanM = right("00" & xarrData(0,0),2)	'決算月
	xintNendoFlg = xarrData(2,0)					'年度ﾌﾗｸﾞ
	xintGetudoFlg = xarrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate,xstrKessanD,xintGetudoFlg,apstrGetudo)
	'年度を検索
	Call csGetGetudoDate(apstrGetudo,xstrKessanD,xintGetudoFlg,apstrKitenbi,xTo)
    apstrSysYear = cfGetTaisyoNendo(apstrGetudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)

	'初期表示日付を算出
	If apintTenpoKbn = "1" Then
		xCol = 4
	Else
		xCol = 5
	End If
	
	If xarrData(xCol,0)="" Or isNull(xarrData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xarrData(xCol,0)
	End If

	xstrDefDay = Format(DateAdd("d",-1*cint(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(xstrDefDay,xstrKessanD,xintGetudoFlg,apstrDefYM)
	'初期表示年度を算出
    apstrDefYear = cfGetTaisyoNendo(apstrDefYM, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
			
	afGetHiduke = True

End Function
%>

<%
function afGetGatudo()
'************************************************************************
'*  関数名      : function afGetGatudo() 
'*  版数        : 001
'*  機能概要    : 月度開始日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
	Dim xintKensu				'件数
	Dim xstrSql					'SQL文字列
	Dim xstrData()				'決算ﾃﾞｰﾀ
	
	'決算日・月度ﾌﾗｸﾞ取得
	xstrSql = ""
	xstrSql = xstrSql & " SELECT M_企業.決算日,"
	xstrSql = xstrSql & "        M_企業.月度ﾌﾗｸﾞ"
	xstrSql = xstrSql & " FROM   M_企業"
	xstrSql = xstrSql & " WHERE  M_企業.企業CD = " & aplngKigyoCd


	Select Case cfMkArraySearchData(xstrSql,xintKensu,xstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetGatudo(kensaku.asp):" & err.Description & "【SQL】" & xstrSql, "Error",Session("PROCID"))
		Call asEditError(1, 0)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Call asEditError(SQL_DATA_NONE, 0)
		exit function
	case SQL_SUCCESS
	end select
		
	call csGetGetudo(apstrSysDate,xstrData(0,0),xstrData(1,0),apstrMonth)								'対象月度取得
	call csGetGetudoDate(apstrMonth,xstrData(0,0),xstrData(1,0),apstrShimeStartDate,apstrShimeEndDate)	'対象日取得

	afGetGatudo = true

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
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'*          　  : Rev.17.1.13 年度表示修正 by 佐藤
'************************************************************************
%>
<%

Dim xintYearRangeFrom		'年表示範囲(From)
Dim xintYearRangeTo			'年表示範囲(To)
Dim apintIndex
Dim xstrDiv
Dim xIdx
Dim xintDfltYear	'対象年初期値
Dim xintDfltMonth	'対象月初期値
Dim xintDfltTenpo	'対象店舗初期値
Dim xintUriage		'純売上か総売上か
Dim xintDay			'同日か同曜日か
Dim xReset          'リセット判定用

	If apblnFlgLinked Then
		'月別予算実績表からリンク時
		xintDfltYear = CInt(Left(Request("hidNendo"), 4))
		xintDfltMonth = CInt(Right(Request("hidNendo"), 2))
		xintDfltTenpo = CLng(Trim(CStr(Request("hidTenpoCd"))))
		xintUriage = 0
		If IsNumeric(Trim(CStr(Request("hidUriage")))) Then
			xintUriage = CInt(Trim(CStr(Request("hidUriage"))))
		End If
		xintDay = 0
		If IsNumeric(Trim(CStr(Request("hidDay")))) Then
			xintDay = CInt(Trim(CStr(Request("hidDay"))))
		End If
	Else
		'通常起動時
		xintDfltYear  = CInt(Left(apstrDefYM, 4))
		xintDfltMonth = CInt(Right(apstrDefYM, 2))
		xintDfltTenpo = aplngTenpoCd
		xintUriage    = 0
		xintDay       = 0
	End If

	xintDfltYear  = CInt(Left(apstrDefYM, 4))
	xintDfltMonth = CInt(Right(apstrDefYM, 2))

	xintYearRangeFrom = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = cint(left(apstrSysDate,4))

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

	if Cint(apintTenpoKbn) = 1 Then
		xstrDiv = "width:760px;height:200px;"
	else
		xstrDiv = "width:760px;height:160px;"
	end if

	'検索条件を設定
	Call asSetSearchItem()
%>

<form name="frmKensaku" id="idFrmKensaku"  method="POST" action="../tar01<%=apintScreenId%>/default.asp" target="_self" onsubmit="return false">

<%'共通セレクトボックス用のhidden%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserID%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrShimeStartDate%>">
        <input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

<!--検索条件ヘッダ-->
<div class="divKensakuFrame">
<table style="width:100%;">
<tr><td>
	<table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
		<colgroup>
		<col width="7%" />
		<col width="25%" />
        <%
        If (apintTenpoKbn = "1") Then
        %>
		<col width="7%" />
		<col width="25%" />
        <%
        End If
        %>
		</colgroup>
<!-- 客数順・金額順・時間順 -->
		<tr>
			<td class="common_search_cell_header">表示順</td>
        	<td class="sub_cell_field">
        		<input type="radio" name="rdoSortOrder" id="rdoSortOrder_1" value="1" <%= cfCompareToChecked(apstrRdoSortOrder, "1")%>>
        		<label for="rdoSortOrder_1">月順　</label>
        		<input type="radio" name="rdoSortOrder" id="rdoSortOrder_2" value="2" <%= cfCompareToChecked(apstrRdoSortOrder, "2")%>>
        		<label for="rdoSortOrder_2">金額順</label>
        		<input type="radio" name="rdoSortOrder" id="rdoSortOrder_3" value="3" <%= cfCompareToChecked(apstrRdoSortOrder, "3")%>>
        		<label for="rdoSortOrder_3">客数順</label>
        	</td>
<%
	'企業表示
	call asMakeHTML_Kigyo
%>
<%
'本部
  If (apintTenpoKbn = "1" And (Cstr(apintScreenId) = "0" Or Cstr(apintScreenId) = "3")) Then
%>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" rowspan="6" style="height:30px;">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
			</td>
			<td class="cell_field cell_select_field" rowspan="5">
				<select id="idTenpoSelector" name="selTenpo" style="display:none;" class="sel_100per" multiple size="10"></select>
			</td>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=apstrTenpoInit%>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
<%Else If (Cstr(apintScreenId) = "0" Or Cstr(apintScreenId) = "3") Then%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>">
	<%End If%>
<%End If%>
        </tr>
		<tr>
			<td class="common_search_cell_header">表示条件</td>
        	<td class="sub_cell_field">
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1"  <%=cfCompareToChecked(apstrRdoUriage, 1)%>>
				  <label for="rdoUriage_1">純売上（税込）</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2"  <%=cfCompareToChecked(apstrRdoUriage, 2)%>>
				  <label for="rdoUriage_2">純売上（税抜）</label>
<%
'本部
  If (apintTenpoKbn = "1") Then
%>
				<br>
<%End If%>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3"  <%=cfCompareToChecked(apstrRdoUriage, 3)%>>
				  <label for="rdoUriage_3">総売上（税込）</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4"  <%=cfCompareToChecked(apstrRdoUriage, 4)%>>
				  <label for="rdoUriage_4">総売上（税抜）</label>
        	</td>
<%
'ｼﾞｰ、ｻﾞｰ
  If (apintTenpoKbn = "1" And (Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2")) Then
%>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" rowspan="5" style="height:30px;">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
			</td>
			<td class="cell_field cell_select_field" rowspan="4">
				<select id="idTenpoSelector" name="selTenpo" style="display:none;" class="sel_100per" multiple size="8"></select>
			</td>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=apstrTenpoInit%>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
<%Else If (Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2") Then%>
	<input type="hidden" name="selTenpo" style="display:none;" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>">
	<%End If%>
<%End If%>
         </tr>
		<tr>
 			<td class="common_search_cell_header" rowspan="2">対象期間</td>
       		<td class="sub_cell_field">
       			<%Call csDateJyokenRdoHtml(apstrRdoDateJyoken)%>
        	</td>
       </tr>
		<tr>
       		<td class="sub_cell_field">
       			<%Call csDateJokenSelectHtml(apstrDefYear, apstrSelGetuYF, apstrSelGetuMF, apstrSelGetuYF, apstrSelGetuMF, "",apstrDefYear , cint(apstrDefYear)-URIAGE_YEARRANGE_PREV, 1, 1, "1")%>
        	
 				<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%= apstrSysYear %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%= apstrSysYear - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%= left(apstrDefYM,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%= left(apstrDefYM,4) - URIAGE_YEARRANGE_PREV %>">
               </td>
        </tr>
<%
'本部
  If (apintTenpoKbn = "1") Then
%>
		<tr>
<!-- 出力内容 -->
			<td class="common_search_cell_header">出力内容</td>
			<td class="cell_field">
				<input type="radio" value="0" name="rdoMeisai" id="rdoMeisai_1" <%= cfCompareToChecked(apstrRdoMeisai, "0")%>>
				  <label for="rdoMeisai_1">店舗明細</label>
				<input type="radio" value="1" name="rdoMeisai" id="rdoMeisai_2" <%= cfCompareToChecked(apstrRdoMeisai, "1")%>>
				  <label for="rdoMeisai_2">総合計</label>
				<input type="radio" value="2" name="rdoMeisai" id="rdoMeisai_3" <%= cfCompareToChecked(apstrRdoMeisai, "2")%>>
				  <label for="rdoMeisai_3">店舗明細+総合計</label>
			</td>
		</tr>
<%Else%>
				<input type="hidden" name="rdoMeisai" value="0">
<%End If%>
	</table>
<%
	If Cstr(request("hidBackflg")) = "1" Then
		xReset = "frmKensaku.reset()"
	Else
		xReset = "frmKensaku.reset();asjLoadCookie('" & apintTenpoKbn & "')"
	End If
%>
</td></tr>
<!-- リセットボタン -->
<tr><td align="right">
		<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
		 onclick="<%=xReset%>;asjGetDispDate('<%=apstrShimeStartDate%>');$('*[name=rdoDateJyoken]:checked').trigger('click');">
</td></tr>
</table>
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidKigyoKbn" value="<%=apintKigyoKbn%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidSelKigyo">
	<input type="hidden" name="hidMvSelKigyo" value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidMvSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidSelMeisaiTenpoCd" value="<%=apstrTenpo%>">
	<input type="hidden" name="hidSelMeisaiKigyoCd" value="<%=apstrKigyo%>">
	<input type="hidden" name="hidRdoSortOrder" value="<%=apstrRdoSortOrder%>">
	<input type="hidden" name="hidRdoUriage" value="<%=apstrRdoUriage%>">
	<input type="hidden" name="hidRdoDateJyoken" value="<%=apstrRdoDateJyoken%>">
	<input type="hidden" name="hidRdoMeisai" value="<%=apstrRdoMeisai%>">
	<input type="hidden" name="hidNextSearchExecuteFlg" value="<%=apstrNextSearchExecuteFlg%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrSelHiYF%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrSelHiMF%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrSelHiDF%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrSelHiYT%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrSelHiMT%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrSelHiDT%>">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
<!-- POSTデータ用 -->
	<input type="hidden" name="hidTukiBetuY">
	<input type="hidden" name="hidTukiBetuM">
	
<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,"",apstrBackURL,apstrSeniMotURL,apstrNextSearchExecuteFlg) 
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>
</div>
</form>

<%
	'店舗検索レイヤー使用
	Call csCreateTenpoSearchHtml()
%>
  
<script Language="JavaScript">
<!--
	asjGetDispDate('<%=apstrShimeStartDate%>')
   if ($("input[name=nextSearchExecuteFlg]").val() != 1){
	asjLoadCookie('<%=apintTenpoKbn%>');
	$("#idTenpoSelector").css("display","");
   }	
-->
</script>

<%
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
'*  更新履歴　  : Rev 11.7.27 新規作成 by T.Yamamura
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
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" align="left">
			</select>
            		<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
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
Sub csDateJyokenRdoHtml(xInitVal)
'************************************************************************
'*  関数名		: Sub csDateJyokenHtml()
'*  機能概要	: 日付の検索条件ラジオボタンのHTMLを生成
'*  引数		: xInitVal : 初期選択値
'*  備考		:
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
%>
<span id="idDateJyokenArea">
	<input type="radio" value="1" name="rdoDateJyoken" id="rdoDateJyoken_1" <%= cfCompareToChecked(xInitVal, "1")%>><label for="rdoDateJyoken_1">年度指定</label>
	<input type="radio" value="2" name="rdoDateJyoken" id="rdoDateJyoken_2" <%= cfCompareToChecked(xInitVal, "2")%>><label for="rdoDateJyoken_2">月度指定</label>
</span>
<%
End Sub
%>

<%
Sub csDateJokenSelectHtml(xInitNendoY, xInitGatsudoY, xInitGatsudoM, xInitDayY, xInitDayM, xInitDayD, xCalenderMaxY, xCalenderMinY, xCalenderTop, xCalenderLeft, xCalenderTitle)
'************************************************************************
'*  関数名		: Sub csDateJyokenHtml()
'*  機能概要	: 日付選択(From)のHTMLを生成
'*  引数		: xInitNendoY    : 初期選択年(年度)
'*				: xInitGatsudoY  : 初期選択年(月度)
'*				: xInitGatsudoM  : 初期選択月(月度)
'*				: xInitDayY      : 初期選択年(日)
'*				: xInitDayM      : 初期選択月(日)
'*				: xInitDayD      : 初期選択日(日)
'*				: xCalenderMaxY  : カレンダー選択可能最大年
'*				: xCalenderMinY  : カレンダー選択可能最小年
'*				: xCalenderTop   : カレンダーTOP位置
'*				: xCalenderLeft  : カレンダーLEFT位置
'*				: xCalenderTitle : カレンダータイトル
'*  備考		:
'*  更新履歴　  : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
<!--
agintTaCommon_InitNendoY_From   = '<%= xInitNendoY%>';
agintTaCommon_InitGatsudoY_From = '<%= xInitGatsudoY%>';
agintTaCommon_InitGatsudoM_From = '<%= Right("0" & xInitGatsudoM, 2)%>';
agintTaCommon_InitDayY_From     = '<%= xInitDayY%>';
agintTaCommon_InitDayM_From     = '<%= Right("0" & xInitDayM, 2)%>';
agintTaCommon_InitDayD_From     = '<%= Right("0" & xInitDayD, 2)%>';
agintTaCommon_CalendarMaxY_From = <%= xCalenderMaxY%>;
agintTaCommon_CalendarMinY_From = <%= xCalenderMinY%>;
//-->
</script>
<span id="idTargetKikanArea_From">
	<%'▽▽▽ 年 ▽▽▽ ※管理者ログイン時はテキスト入力%>
	<span id="idTargetKikanArea_From_Year">
		<%If Trim(CStr(Session("ComType"))) = "1" Then%>
		<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" maxlength="4" value="">年
		<%Else%>
		<select id="idFromYear" name="selFromYear" onchange="cfGetYoubi_From();">
		</select>
		<label>年</label>
	</span>
	<%End If%>
	<%'▽▽▽ 月 ▽▽▽%>
	<span id="idTargetKikanArea_From_Month">
		<select id="idFromMonth" name="selFromMonth" onchange="cfGetYoubi_From();">
			<%For xIdx = 1 To 12%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>
		<label>月</label>
	</span>
	<%'▽▽▽ 日 ▽▽▽%>
	<span id="idTargetKikanArea_From_Day">
		<select id="idFromDay" name="selFromDay" onchange="cfGetYoubi_From();">
			<%For xIdx = 1 To 31%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>日
		<font id="idFromYoubi"></font>&nbsp;
	</span>
</span>
<%
End Sub
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.31 新規作成 by T.Yamamura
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

		apstrRdoDateJyoken    = xKensaku("rdoDateJyoken")	'年/月/日

		apstrSelNenF  = xKensaku("selFromYear")
		apstrSelGetuYF = xKensaku("selFromYear")
		apstrSelGetuMF = xKensaku("selFromMonth")
		apstrSelHiYF  = xKensaku("selFromYear")
		apstrSelHiMF = xKensaku("selFromMonth")
		apstrSelHiDF   = xKensaku("selFromDay")


'		If apstrKikan = 2 Then
'			apstrSelNenT  = xKensaku("selToYear")
'			apstrSelGetuYT = xKensaku("selToYear")
'			apstrSelGetuMT = xKensaku("selToMonth")
'			apstrSelHiYT  = xKensaku("selToYear")
'			apstrSelHiMT = xKensaku("selToMonth")
'			apstrSelHiDT   = xKensaku("selToDay")
'		End If
		
		'出力順
		if xKensaku("rdoSortOrder") <> "" then
			apstrRdoSortOrder  = xKensaku("rdoSortOrder") 
		else 
			apstrRdoSortOrder  = "1" 
		end if
		
		'出力内容
		if xKensaku("rdoShuturyoku") <> "" then
			apstrRdoMeisai  = xKensaku("rdoShuturyoku") 
		else 
			apstrRdoMeisai  = "2" 
		end if
		
		'売上金額
		if xKensaku("rdoUriage") <> "" then
			apstrRdoUriage  = xKensaku("rdoUriage") 
		else 
			apstrRdoUriage  = "2" 
		end if
		
		'対象期間
		if xKensaku("rdoDateJyoken") <> "" then
			apstrRdoDateJyoken  = xKensaku("rdoDateJyoken") 
		else 
			apstrRdoDateJyoken  = "2" 
		end if

		'選択企業CD
		if xKensaku("KigyoCd") <> "" then
			apstrSelKigyo = xKensaku("KigyoCd")
		end if
		
		'抽出対象店舗CD
		if xKensaku("MeisaiselTenpo") <> "" then
			apstrTenpo = xKensaku("MeisaiselTenpo")
		end if
		
        '抽出対象企業CD
		if xKensaku("MeisaiselKigyo") <> "" then
			apstrKigyo = xKensaku("MeisaiselKigyo")
		end if
	
        '検索条件店舗リスト
		if xKensaku("TenpoCd") <> "" then
			apstrTenpoInit = xKensaku("TenpoCd")
		Else
			apstrTenpoInit = "0"		
		end if

		'次画面での検索実行ﾌﾗｸﾞ
		if xKensaku("nextSearchExecuteFlg") <> "" then
			apstrNextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")
		else
			apstrNextSearchExecuteFlg = ""
		end if
	end if
	
	'初期値設定
	if apstrRdoSortOrder = "" then apstrRdoSortOrder = "1" end if
	if apstrRdoUriage = "" then	apstrRdoUriage = "1" end if
	if apstrRdoDateJyoken = "" then	apstrRdoDateJyoken = "1" end if
	if apstrRdoMeisai = "" then	apstrRdoMeisai = "2" end if
'	If apstrSelNenF = ""   Then apstrSelNenF = apstrDefYear End If
	If apstrSelGetuYF = "" Then apstrSelGetuYF = DatePart("yyyy", apstrDefYM) End If
	If apstrSelGetuMF = "" Then apstrSelGetuMF =  Right("0" & DatePart("m", apstrDefYM),2) End If
'	If apstrSelHiYF = ""   Then apstrSelHiYF = DatePart("yyyy", apstrDefDay) End If
'	If apstrSelHiMF = ""   Then apstrSelHiMF = Right("0" & DatePart("m", apstrDefDay),2) End If
'	If apstrSelHiDF = ""   Then apstrSelHiDF = Right("0" & DatePart("d", apstrDefDay),2) End If
'	If apstrSelNenT = ""   Then apstrSelNenT = apstrDefYear End If
'	If apstrSelGetuYT = "" Then apstrSelGetuYT = DatePart("yyyy", apstrDefMonth) End If
'	If apstrSelGetuMT = "" Then apstrSelGetuMT =  Right("0" & DatePart("m", apstrDefMonth),2) End If
'	If apstrSelHiYT = ""   Then apstrSelHiYT = DatePart("yyyy", apstrDefDay) End If
'	If apstrSelHiMT = ""   Then apstrSelHiMT = Right("0" & DatePart("m", apstrDefDay),2) End If
'	If apstrSelHiDT = ""   Then apstrSelHiDT = Right("0" & DatePart("d", apstrDefDay),2) End If

	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotURL)

End Sub
%>
