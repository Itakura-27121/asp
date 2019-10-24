<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>メニュー分類選択</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	Const TABLE_WIDTH = "600px"
	Dim agstrShiteiType		'指定タイプ（"bunrui"(規定値) or "menu" or "tenmenu"）
	Dim aglngKigyoCd		'企業CD
	Dim aglngTengyoCd		'店舗・業態CD
	Dim agintMenuKbn		'分類設定区分
	Dim agintDispMenu		'表示メニュー
	Dim agintHyoujiKensu	'表示件数
	Dim agintHyoujiSelect	'選択
	Dim agstrMenuKbn
	agstrMenuKbn = Array("業態","店舗","共通")
	
	'メイン
	call asMain
	
Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 指定タイプ
	agstrShiteiType = Request("ShiteiType")
	if agstrShiteiType <> "menu" and agstrShiteiType <> "tenmenu" then
		agstrShiteiType = "bunrui"
	end if
	
	' 企業CD
	aglngKigyoCd = Session("WK_ComCD")
	' 店舗・業態CD
	aglngTengyoCd = afGetRequestLng("TengyoCd")
	' 分類設定区分
	agintMenuKbn = afGetRequestInt("MenuKbn", 0, 2)
	' 表示メニュー
	agintDispMenu = afGetRequestInt("DispMenu", 0, 1)
	' 選択
	agintHyoujiSelect = afGetRequestInt("HyoujiSelect", 0, 2)
	
	if agstrShiteiType = "bunrui" then
		' 分類に対するメニュー指定
		call asMeisaiBunruiHtml()
	elseif agstrShiteiType = "menu" then
		' メニューに対する分類指定
		call asMeisaiMenuHtml()
	elseif agstrShiteiType = "tenmenu" then
		' メニューに対する分類指定（店舗メニューから起動）
		call asMeisaiTenMenuHtml()
	else
		' 分類に対するメニュー指定
		call asMeisaiBunruiHtml()
	end if
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　分類指定時用の処理　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asMeisaiBunruiHtml()
'************************************************************************
'*  関数名      : Sub asMeisaiBunruiHtml()
'*  版数        : 001
'*  機能概要    : 分類に対するメニュー指定のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintBunruiKbn		'分類区分
Dim aplngBunruiCode		'分類コード
Dim aplngMenuGroupCd	'メニューグループCD
Dim aplngMenuBumonCd	'メニュー部門CD
Dim apstrHiduke			'日付
Dim aplngMenuCdFrom		'メニューCDFrom
Dim aplngMenuCdTo		'メニューCDTo
Dim apstrMenuNm			'メニュー名称
Dim apCheckboxList		'チェックボックスのリスト
Dim xKeyCD				'KeyCD
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xSql			'SQL文
Dim xList			'一時リスト
Dim xAddList()		'一時リスト（更新INSERT対象）
Dim xDelMenuList	'削除用ｶﾝﾏ区切りｼﾝｸﾞﾙｺｰﾃｰｼｮﾝ付きﾒﾆｭｰﾘｽﾄ
Dim apstrSysDate	'更新日時
Dim xRecCont		'更新件数
Dim xBunruiNm		'検索結果(OUT)（[ﾒﾆｭｰ分類名称]）
Dim xTengyoLbl		'店舗名 or 業態名
Dim xTengyoNm		'検索結果(OUT)（店舗名称 or 業態名称）
Dim xGyotaiNm		'検索結果(OUT)（業態名称）
Dim xResultValue	'検索結果戻り値
Dim xMenuCount		'メニューレコード数(OUT)
Dim xMenuTbl()		'メニュー格納テーブル(OUT)
Dim xPageHoukou		'ページ遷移方向
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
	' 表示件数
	agintHyoujiKensu = afGetRequestInt("HyoujiKensu", 5, 25)
	' 分類区分
	apintBunruiKbn = afGetRequestInt("BunruiKbn", 1, 2)
	' 分類コード
	aplngBunruiCode = afGetRequestLng("BunruiCode")
	' メニューグループCD
	aplngMenuGroupCd = afGetRequestLng("MenuGroupCd")
	' メニュー部門CD
	aplngMenuBumonCd = afGetRequestLng("MenuBumonCd")
	' 日付
	apstrHiduke = Request("Hiduke")
	' メニューCDFrom
	aplngMenuCdFrom = Request("MenuCdFrom")
	' メニューCDTo
	aplngMenuCdTo = Request("MenuCdTo")
	' メニュー名称
	apstrMenuNm = Request("MenuNm")
	'チェックのリスト(""でない場合、更新希望アリ)
	apCheckboxList = Request("hidCheckboxList")
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
	if agintMenuKbn <> 1 and agintDispMenu = 1 then
		'分類設定区分:店舗でない & 表示メニュー:店舗ﾒﾆｭｰ ⇒ 店舗CDから業態CDを取得
		if Not(afGetGyotaiCd4Tenpo(aglngTengyoCd,xKeyCD,False)) then
			call cfCloseDatabase
			exit sub
		end if
	else
		xKeyCD = aglngTengyoCd
	end if
	
	if agintMenuKbn = 2 and agintDispMenu = 1 then
		if Not(afGetGyotaiNm4Tenpo(aglngTengyoCd, xGyotaiNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
		agstrMenuKbn(agintMenuKbn) = "共通（業態：" & xGyotaiNm & "）"
	end if
	
	if apCheckboxList <> "" then
		' 更新処理実施
		'削除・追加リスト取得
		xList = Split(Trim(apCheckboxList), ",")
		xIdx2 = 0
		xDelMenuList = ""
		Redim xAddList(UBound(xList,1))
		for xIdx = 0 to UBound(xList,1)
			'追加リスト作成
			if CBool(Request("chkSelect_" & xList(xIdx))) then
				xAddList(xIdx2) = xList(xIdx)
				xIdx2 = xIdx2 + 1
			end if
			'削除カンマ区切りリスト作成
			if xIdx = 0 then
				xDelMenuList = "'" & xList(xIdx) & "'"
			else
				xDelMenuList = xDelMenuList & ",'" & xList(xIdx) & "'"
			end if
		next
		
		'SQL文（削除）
		xSql = "DELETE FROM [M_ﾒﾆｭｰ分類選択]"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] = " & aplngBunruiCode
		xSql = xSql & " AND Key区分 = " & agintMenuKbn
		xSql = xSql & " AND KeyCD = " & xKeyCD
		
		xSql = xSql & " AND [ﾒﾆｭｰCD] IN (" & xDelMenuList & ")"
		' DELETE実行
		objConn.execute xSql,xRecCont
		
		if err=0 then
			CALL csInsLog(1,xSql,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'エラー
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(230)
			call cfCloseDatabase
			exit sub
		end if
		
		'更新日付取得
		apstrSysDate=cfSetDatetime()

		'追加処理
		Redim Preserve xAddList(xIdx2-1)
		for xIdx = 0 to UBound(xAddList,1)
			if xAddList(xIdx) = "" then exit for
			'SQL文（挿入）
			xSql = "INSERT INTO [M_ﾒﾆｭｰ分類選択] "
			xSql = xSql & "(企業CD,[ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],Key区分,KeyCD,[ﾒﾆｭｰCD],[ﾕｰｻﾞID],[更新日付])"
			xSql = xSql & " VALUES "
			xSql = xSql & "(" & aglngKigyoCd
			xSql = xSql & "," & apintBunruiKbn
			xSql = xSql & "," & aplngBunruiCode
			xSql = xSql & "," & agintMenuKbn
			xSql = xSql & "," & xKeyCD
			xSql = xSql & ",'" & xAddList(xIdx) & "'"
			xSql = xSql & ",'" & Session("LogonID") & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			xSql = xSql & ")"
			' INSERT実行
			objConn.EXECUTE xSql,xRecCont
			if err=0 then
				CALL csInsLog(1,xSql,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			else
				'エラー
				CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(240)
				call cfCloseDatabase
				exit sub
			end if
		next
		if xPageHoukou = 0 then
			call asDisplayMsgBunrui(apintBunruiKbn,aplngBunruiCode,aplngMenuGroupCd,aplngMenuBumonCd, _
					apstrHiduke,aplngMenuCdFrom,aplngMenuCdTo,apstrMenuNm,xRcdNumber)
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	' [ﾒﾆｭｰ分類名称]データを取得
	if Not(afGetMenuBunruiNm(apintBunruiKbn,aplngBunruiCode,xBunruiNm,False)) then
		call cfCloseDatabase
		exit sub
	end if
	
	if agintDispMenu = 1 then
		xTengyoLbl = "店舗名"
		' 店舗名称データを取得
		if Not(afGetTenpoNm(aglngTengyoCd, xTengyoNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
	else
		xTengyoLbl = "業態名"
		' 業態名称データを取得
		if Not(afGetGyotaiNm(aglngTengyoCd, xTengyoNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	' [ﾒﾆｭｰCD],[ﾒﾆｭｰ名称]データを取得
	'SQL文
	if agintDispMenu = 1 then
		xSql = "SELECT [ﾒﾆｭｰCD],[ﾒﾆｭｰ名称],ISNULL(CHECKED, '') AS CHECKED"
		xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ]"
		xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門]"
		xSql = xSql & " ON [M_店舗ﾒﾆｭｰ].企業CD = [M_店舗ﾒﾆｭｰ部門].企業CD"
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].店舗CD = [M_店舗ﾒﾆｭｰ部門].店舗CD"
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		if agintHyoujiSelect = 1 then
			xSql = xSql & " INNER JOIN"
		else
			xSql = xSql & " LEFT JOIN"
		end if
		xSql = xSql & "(SELECT [ﾒﾆｭｰCD] As CODE, 'checked' AS CHECKED FROM [M_ﾒﾆｭｰ分類選択]"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] = " & aplngBunruiCode
		xSql = xSql & " AND Key区分 = " & agintMenuKbn
		xSql = xSql & " AND KeyCD = " & xKeyCD
		xSql = xSql & ") AS [W_分類選択]"
		xSql = xSql & " ON [ﾒﾆｭｰCD] = CODE"
		xSql = xSql & " "
		xSql = xSql & "WHERE [M_店舗ﾒﾆｭｰ].企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].店舗CD = " & aglngTengyoCd
		if aplngMenuGroupCd <> 0 then
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = " & aplngMenuGroupCd
		end if
		if aplngMenuBumonCd <> 0 then
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = " & aplngMenuBumonCd
		end if
		if apstrHiduke <> "/00/00" then
			xSql = xSql & " AND 予約日 <= '" & apstrHiduke & "' AND 終了日 >= '" & apstrHiduke & "'"
		end if
		if aplngMenuCdFrom <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] >= '" & aplngMenuCdFrom & "'"
		end if
		if aplngMenuCdTo <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] <= '" & aplngMenuCdTo & "'"
		end if
		if apstrMenuNm <> "" then
			xSql = xSql & " AND ([ﾒﾆｭｰ名称] like '%" & apstrMenuNm & "%' OR [新ﾒﾆｭｰ名称] like '%" & apstrMenuNm & "%')"
		end if
		if agintHyoujiSelect = 2 then
			xSql = xSql & " AND CHECKED IS NULL"
		end if
		xSql = xSql & " ORDER BY [ﾒﾆｭｰCD]"
	else
		xSql = "SELECT [ﾒﾆｭｰCD],[ﾒﾆｭｰ名称],ISNULL(CHECKED, '') AS CHECKED"
		xSql = xSql & " FROM [M_ﾒﾆｭｰ]"
		xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ部門]"
		xSql = xSql & " ON [M_ﾒﾆｭｰ].企業CD = [M_ﾒﾆｭｰ部門].企業CD"
		xSql = xSql & " AND [M_ﾒﾆｭｰ].業態CD = [M_ﾒﾆｭｰ部門].業態CD"
		xSql = xSql & " AND [M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		if agintHyoujiSelect = 1 then
			xSql = xSql & " INNER JOIN"
		else
			xSql = xSql & " LEFT JOIN"
		end if
		xSql = xSql & "(SELECT [ﾒﾆｭｰCD] As CODE, 'checked' AS CHECKED FROM [M_ﾒﾆｭｰ分類選択]"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] = " & aplngBunruiCode
		xSql = xSql & " AND Key区分 = " & agintMenuKbn
		xSql = xSql & " AND KeyCD = " & xKeyCD
		xSql = xSql & ") AS [W_分類選択]"
		xSql = xSql & " ON [ﾒﾆｭｰCD] = CODE"
		xSql = xSql & " "
		xSql = xSql & "WHERE [M_ﾒﾆｭｰ].企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [M_ﾒﾆｭｰ].業態CD = " & aglngTengyoCd
		if aplngMenuGroupCd <> 0 then
			xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = " & aplngMenuGroupCd
		end if
		if aplngMenuBumonCd <> 0 then
			xSql = xSql & " AND [M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = " & aplngMenuBumonCd
		end if
		if apstrHiduke <> "/00/00" then
			xSql = xSql & " AND 予約日 <= '" & apstrHiduke & "' AND 終了日 >= '" & apstrHiduke & "'"
		end if
		if aplngMenuCdFrom <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] >= '" & aplngMenuCdFrom & "'"
		end if
		if aplngMenuCdTo <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] <= '" & aplngMenuCdTo & "'"
		end if
		if apstrMenuNm <> "" then
			xSql = xSql & " AND ([ﾒﾆｭｰ名称] like '%" & apstrMenuNm & "%' OR [新ﾒﾆｭｰ名称] like '%" & apstrMenuNm & "%')"
		end if
		if agintHyoujiSelect = 2 then
			xSql = xSql & " AND CHECKED IS NULL"
		end if
		xSql = xSql & " ORDER BY [ﾒﾆｭｰCD]"
	end if
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xMenuCount,xMenuTbl,False)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(220)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(221)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(222)
		call cfCloseDatabase
		exit sub
	end select
	
	' DB接続解除
	call cfCloseDatabase
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xMenuCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	apCheckboxList = ""
	for xIdx = 0 to UBound(xMenuTbl,2)
		apCheckboxList = apCheckboxList & xMenuTbl(0,xIdx) & ","
	next
	apCheckboxList = Left(apCheckboxList, Len(apCheckboxList)-1)
%>
<SCRIPT Language="JavaScript">
<!--
//前のデータ
function movePrev() {
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.hidCheckboxList.value = "";
	frmSelect.submit();
}
//次のデータ
function moveNext() {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidCheckboxList.value = "";
	frmSelect.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmSelect.hidCheckboxList.value = "";
	frmSelect.submit();
}
//更新して前へ
function movePrevUpdate() {
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.submit();
}
//更新して次へ
function moveNextUpdate() {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.submit();
}
//更新
function update() {
	frmSelect.hidKensakuHoukou.value=0;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (<% =(xPage - 2) %>);
	frmSelect.submit();
}
//全選択
function allSelect() {
<%
	for xIdx = 0 to UBound(xMenuTbl,2)
%>	frmSelect.chkSelect_<% = xMenuTbl(0,xIdx) %>.checked = true;
<%
	next
%>
}
//選択解除
function allClear() {
<%
	for xIdx = 0 to UBound(xMenuTbl,2)
%>	frmSelect.chkSelect_<% = xMenuTbl(0,xIdx) %>.checked = false;
<%
	next
%>
}
-->
</SCRIPT>
<body>
	<center>
	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<!-- メニュー分類 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="left" WIDTH="100px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">メニュー分類<% = apintBunruiKbn %></font>
		</td>
		<td NOWRAP>
			<% = xBunruiNm %>
		</td>
	</tr>
	<tr><!-- 店舗名／業態名 -->
		<td NOWRAP ALIGN="left" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><% =xTengyoLbl %></font>
		</td>
		<td NOWRAP>
			<% =xTengyoNm %>
		</td>
	</tr>
	<tr><!-- 分類設定区分 -->
		<td NOWRAP ALIGN="left" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類設定区分</font>
		</td>
		<td NOWRAP>
			<% =agstrMenuKbn(agintMenuKbn) %>
		</td>
	</tr>
	</table>
	<!-- ボタン群 -->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
			<input type="button" value="更新して前へ" name="btnPrevUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="movePrevUpdate();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="前のデータ" name="btnPrev" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="次のデータ" name="btnNext" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="更新して次へ" name="btnNextUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="moveNextUpdate();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<input type="button" value="更新" name="btnUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="update()">
		</td>
		<td NOWRAP>
			<input type="button" value="入力リセット" name="btnReset" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="reset()">
		</td>
		<td NOWRAP>
			<input type="button" value="全選択" name="btnAllSelect" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allSelect()">
		</td>
		<td NOWRAP>
			<input type="button" value="選択解除" name="btnAllClear" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allClear()">
		</td>
	</tr>
	</table>
	<!-- メニュー -->
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td colspan="3" ALIGN="center">
			<font color="white">
				メニュー：<strong><% = xMenuCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%>
				</select>
				 / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	<tr>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー名称</font>
		</td>
	</tr>
<%
	for xIdx = 0 to UBound(xMenuTbl,2)
%>	<tr>
		<td>
			<input type="checkbox" name="chkSelect_<% = xMenuTbl(0,xIdx) %>" value="true" <% = xMenuTbl(2,xIdx) %>>
		</td>
		<td>
			<% = xMenuTbl(0,xIdx) %>
		</td>
		<td>
			<% = xMenuTbl(1,xIdx) %>
		</td>
	</tr>
<%
	next
%>
	</table>
	<br>
	<input type="hidden" name="ShiteiType" value="bunrui">
	<input type="hidden" name="BunruiKbn" value="<% =apintBunruiKbn %>">
	<input type="hidden" name="BunruiCode" value="<% =aplngBunruiCode %>">
	<input type="hidden" name="HyoujiKensu" value="<% =agintHyoujiKensu %>">
	<input type="hidden" name="DispMenu" value="<% =agintDispMenu %>">
	<input type="hidden" name="MenuKbn" value="<% =agintMenuKbn %>">
	<input type="hidden" name="TengyoCd" value="<% =aglngTengyoCd %>">
	<input type="hidden" name="MenuGroupCd" value="<% =aplngMenuGroupCd %>">
	<input type="hidden" name="MenuBumonCd" value="<% =aplngMenuBumonCd %>">
	<input type="hidden" name="Hiduke" value="<% =apstrHiduke %>">
	<input type="hidden" name="MenuCdFrom" value="<% =aplngMenuCdFrom %>">
	<input type="hidden" name="MenuCdTo" value="<% =aplngMenuCdTo %>">
	<input type="hidden" name="MenuNm" value="<% =apstrMenuNm %>">
	<input type="hidden" name="HyoujiSelect" value="<% =agintHyoujiSelect %>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	<input type="hidden" name="hidCheckboxList" value="<% =apCheckboxList %>">
	</form>
	</center>
</body>
</html>

<%
end sub


Sub asDisplayMsgBunrui(apintBunruiKbn,aplngBunruiCode,aplngMenuGroupCd,aplngMenuBumonCd,apstrHiduke,aplngMenuCdFrom,aplngMenuCdTo,apstrMenuNm,xRcdNumber)
'************************************************************************
'*  関数名      : asDisplayMsgBunrui()
'*  版数        : 001
'*  機能概要    : 更新成功表示HTML文作成
'*  引数        : 戻り用パラメタ
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong>更新を完了しました</strong></font>
<%'	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai">
'	<input type="hidden" name="ShiteiType" value="bunrui">
'	<input type="hidden" name="BunruiKbn" value="% =apintBunruiKbn %">
'	<input type="hidden" name="BunruiCode" value="% =aplngBunruiCode %">
'	<input type="hidden" name="HyoujiKensu" value="% =agintHyoujiKensu %">
'	<input type="hidden" name="DispMenu" value="% =agintDispMenu %">
'	<input type="hidden" name="MenuKbn" value="% =agintMenuKbn %">
'	<input type="hidden" name="TengyoCd" value="% =aglngTengyoCd %">
'	<input type="hidden" name="MenuGroupCd" value="% =aplngMenuGroupCd %">
'	<input type="hidden" name="MenuBumonCd" value="% =aplngMenuBumonCd %">
'	<input type="hidden" name="Hiduke" value="% =apstrHiduke %">
'	<input type="hidden" name="MenuCdFrom" value="% =aplngMenuCdFrom %">
'	<input type="hidden" name="MenuCdTo" value="% =aplngMenuCdTo %">
'	<input type="hidden" name="MenuNm" value="% =apstrMenuNm %">
'	<input type="hidden" name="HyoujiSelect" value="% =agintHyoujiSelect %">
'	<input type="hidden" name="hidKensakuHoukou" value="1">
'	<input type="hidden" name="hidRcdNumber" value="% =xRcdNumber %">
'	<input type="hidden" name="hidCheckboxList" value="">
'	<input type="submit" value="戻る" name="btnReturn" style="HEIGHT: 25px; WIDTH: 100px">
'	</form>
%>		</td>
	</tr>
	</table>
</body>
</html>
<%
End sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　メニュー指定時用の処理　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asMeisaiMenuHtml()
'************************************************************************
'*  関数名      : Sub asMeisaiMenuHtml()
'*  版数        : 001
'*  機能概要    : メニューに対する分類指定のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintBunruiKbn		'分類区分
Dim aplngMenuCode		'メニューCD
Dim aplngBunruiCdFrom	'分類CDFrom
Dim aplngBunruiCdTo		'分類CDTo
Dim apstrBunruiNm		'分類名称
Dim apCheckboxList(2)		'チェックボックスのリスト
Dim xKeyCD				'KeyCD
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xIdx3			'一時INDEX
Dim xSql			'SQL文
Dim xList			'一時リスト
Dim xAddList()		'一時リスト（更新INSERT対象）
Dim apstrSysDate	'更新日時
Dim xRecCont		'更新件数
Dim xTengyoLbl		'店舗名 or 業態名
Dim xTengyoNm		'検索結果(OUT)（店舗名称 or 業態名称）
Dim xGyotaiNm		'検索結果(OUT)（業態名称）
Dim xMenuNm			'検索結果(OUT)（[ﾒﾆｭｰ名称]）
Dim xResultValue	'検索結果戻り値
Dim xBunruiCount	'メニュー分類レコード数(OUT)
Dim xBunruiTbl()	'メニュー分類格納テーブル(OUT)
Dim xPageHoukou		'ページ遷移方向
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xBunruiKbn		'一時分類区分
	' 表示件数
	agintHyoujiKensu = afGetRequestInt("HyoujiKensu", 5, 25)
	' メニューCD
	aplngMenuCode = request("MenuCode")
	' 分類区分
	apintBunruiKbn = afGetRequestInt("BunruiKbn", 0, 2)
	' 分類CDFrom
	aplngBunruiCdFrom = afGetRequestLng("BunruiCdFrom")
	' 分類CDTo
	aplngBunruiCdTo = afGetRequestLng("BunruiCdTo")
	if aplngBunruiCdTo = 0 then
		aplngBunruiCdTo = 9999
	end if
	' 分類名称
	apstrBunruiNm = Request("BunruiNm")
	'チェックのリスト(""でない場合、更新希望アリ)
	apCheckboxList(0) = Request("hidCheckboxList1")
	apCheckboxList(1) = Request("hidCheckboxList2")
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
	if agintMenuKbn <> 1 and agintDispMenu = 1 then 
		'分類設定区分:店舗でない & 表示メニュー:店舗ﾒﾆｭｰ ⇒ 店舗CDから業態CDを取得
		if Not(afGetGyotaiCd4Tenpo(aglngTengyoCd,xKeyCD,False)) then
			call cfCloseDatabase
			exit sub
		end if
	else
		xKeyCD = aglngTengyoCd
	end if
	
	if agintMenuKbn = 2 and agintDispMenu = 1 then
		if Not(afGetGyotaiNm4Tenpo(aglngTengyoCd, xGyotaiNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
		agstrMenuKbn(agintMenuKbn) = "共通（業態：" & xGyotaiNm & "）"
	end if
	
	Dim flgKousin
	flgKousin = False
	for xIdx3 = 0 to 1
		if apCheckboxList(xIdx3) <> "" then
			' 更新処理実施
			'SQL文（削除）
			xSql = "DELETE FROM [M_ﾒﾆｭｰ分類選択]"
			xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & (xIdx3 + 1)
			xSql = xSql & " AND [ﾒﾆｭｰ分類CD] IN (" & apCheckboxList(xIdx3) & ")"
			xSql = xSql & " AND Key区分 = " & agintMenuKbn
			xSql = xSql & " AND KeyCD = " & xKeyCD
			xSql = xSql & " AND [ﾒﾆｭｰCD] = '" & aplngMenuCode & "'"
			' DELETE実行
			objConn.execute xSql,xRecCont
			
			if err=0 then
				CALL csInsLog(1,xSql,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			else
				'エラー
				CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(230)
				call cfCloseDatabase
				exit sub
			end if
			'更新日付取得
			apstrSysDate=cfSetDatetime()
			'追加リスト取得
			xList = Split(Trim(apCheckboxList(xIdx3)), ",")
			xIdx2 = 0
			Redim xAddList(UBound(xList,1))
			for xIdx = 0 to UBound(xList,1)
				if CBool(Request("chkSelect_" & (xIdx3 + 1) & "_" & xList(xIdx))) then
					xAddList(xIdx2) = xList(xIdx)
					xIdx2 = xIdx2 + 1
				end if
			next
			Redim Preserve xAddList(xIdx2-1)
			for xIdx = 0 to UBound(xAddList,1)
				if xAddList(xIdx) = "" then exit for
				'SQL文（挿入）
				xSql = "INSERT INTO [M_ﾒﾆｭｰ分類選択] "
				xSql = xSql & "(企業CD,[ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],Key区分,KeyCD,[ﾒﾆｭｰCD],[ﾕｰｻﾞID],[更新日付])"
				xSql = xSql & " VALUES "
				xSql = xSql & "(" & aglngKigyoCd
				xSql = xSql & "," & (xIdx3 + 1)
				xSql = xSql & "," & xAddList(xIdx)
				xSql = xSql & "," & agintMenuKbn
				xSql = xSql & "," & xKeyCD
				xSql = xSql & ",'" & aplngMenuCode & "'"
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & apstrSysDate & "'"
				xSql = xSql & ")"
				' INSERT実行
				objConn.EXECUTE xSql,xRecCont
				if err=0 then
					CALL csInsLog(1,xSql,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				else
					'エラー
					CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(240)
					call cfCloseDatabase
					exit sub
				end if
			next
			flgKousin = True
		end if
	next
	if flgKousin Then
		if xPageHoukou = 0 then
			call asDisplayMsgMenu(aplngMenuCode,apintBunruiKbn,aplngBunruiCdFrom,aplngBunruiCdTo, _
					apstrBunruiNm,xRcdNumber)
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	if agintDispMenu = 1 then
		xTengyoLbl = "店舗名"
		' 店舗名称データを取得
		if Not(afGetTenpoNm(aglngTengyoCd, xTengyoNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
		' [ﾒﾆｭｰ名称]データを取得
		if Not(afGetTenpoMenuNm(aglngTengyoCd,aplngMenuCode,xMenuNm,False)) then
			call cfCloseDatabase
			exit sub
		end if
	else
		xTengyoLbl = "業態名"
		' 業態名称データを取得
		if Not(afGetGyotaiNm(aglngTengyoCd, xTengyoNm, False)) then
			call cfCloseDatabase
			exit sub
		end if
		' [ﾒﾆｭｰ名称]データを取得
		if Not(afGetGyotaiMenuNm(aglngTengyoCd,aplngMenuCode,xMenuNm,False)) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	' [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称]データを取得
	'SQL文
	xSql = "SELECT [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称],ISNULL(CHECKED, '') AS CHECKED FROM [M_ﾒﾆｭｰ分類]"
	if agintHyoujiSelect = 1 then
		xSql = xSql & " INNER JOIN"
	else
		xSql = xSql & " LEFT JOIN"
	end if
	xSql = xSql & "(SELECT [ﾒﾆｭｰ分類区分] AS KUBUN, [ﾒﾆｭｰ分類CD] AS CODE, 'checked' AS CHECKED FROM [M_ﾒﾆｭｰ分類選択]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND Key区分 = " & agintMenuKbn
	xSql = xSql & " AND KeyCD = " & xKeyCD
	xSql = xSql & " AND [ﾒﾆｭｰCD] = '" & aplngMenuCode & "'"
	xSql = xSql & ") AS [W_分類選択]"
	xSql = xSql & " ON [ﾒﾆｭｰ分類区分] = KUBUN AND [ﾒﾆｭｰ分類CD] = CODE"
	xSql = xSql & " "
	xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd
	if apintBunruiKbn <> 0 then
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
	end if
	xSql = xSql & " AND [ﾒﾆｭｰ分類CD] >= " & aplngBunruiCdFrom & " AND [ﾒﾆｭｰ分類CD] <= " & aplngBunruiCdTo
	if apstrBunruiNm <> "" then
		xSql = xSql & " AND [ﾒﾆｭｰ分類名称] like '%" & apstrBunruiNm & "%'"
	end if
	if agintHyoujiSelect = 2 then
		xSql = xSql & " AND CHECKED IS NULL"
	end if
	xSql = xSql & " ORDER BY [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD]"
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xBunruiCount,xBunruiTbl,False)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(210)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(211)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(212)
		call cfCloseDatabase
		exit sub
	end select
	
	' DB接続解除
	call cfCloseDatabase
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xBunruiCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	apCheckboxList(0) = ""
	apCheckboxList(1) = ""
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) = 1 then
			apCheckboxList(0) = apCheckboxList(0) & xBunruiTbl(1,xIdx) & ","
		else
			apCheckboxList(1) = apCheckboxList(1) & xBunruiTbl(1,xIdx) & ","
		end if
	next
	if apCheckboxList(0) <> "" then
		apCheckboxList(0) = Left(apCheckboxList(0), Len(apCheckboxList(0))-1)
	end if
	if apCheckboxList(1) <> "" then
		apCheckboxList(1) = Left(apCheckboxList(1), Len(apCheckboxList(1))-1)
	end if
%>
<SCRIPT Language="JavaScript">
<!--
//前のデータ
function movePrev() {
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.hidCheckboxList1.value = "";
	frmSelect.hidCheckboxList2.value = "";
	frmSelect.submit();
}
//次のデータ
function moveNext() {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidCheckboxList1.value = "";
	frmSelect.hidCheckboxList2.value = "";
	frmSelect.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmSelect.hidCheckboxList1.value = "";
	frmSelect.hidCheckboxList2.value = "";
	frmSelect.submit();
}
//更新して前へ
function movePrevUpdate() {
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.submit();
}
//更新して次へ
function moveNextUpdate() {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.submit();
}
//更新
function update() {
	frmSelect.hidKensakuHoukou.value=0;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (<% =(xPage - 2) %>);
	frmSelect.submit();
}
//全選択
function allSelect() {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
%>	frmSelect.chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>.checked = true;
<%
	next
%>
}
//選択解除
function allClear() {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
%>	frmSelect.chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>.checked = false;
<%
	next
%>
}
-->
</SCRIPT>
<body>
	<center>
	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<!-- メニュー -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="left" WIDTH="100px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr><!-- 店舗名／業態名 -->
		<td NOWRAP>
			<font color="white"><% =xTengyoLbl %></font>
		</td>
		<td NOWRAP>
			<% =xTengyoNm %>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">メニュー名称</font>
		</td>
		<td NOWRAP>
			<% = xMenuNm %>
		</td>
	</tr>
	<tr><!-- 分類設定区分 -->
		<td NOWRAP ALIGN="left" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類設定区分</font>
		</td>
		<td NOWRAP>
			<% =agstrMenuKbn(agintMenuKbn) %>
		</td>
	</tr>
	</table>
	<!-- ボタン群 -->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
			<input type="button" value="更新して前へ" name="btnPrevUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="movePrevUpdate();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="前のデータ" name="btnPrev" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="次のデータ" name="btnNext" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
		<td NOWRAP>
			<input type="button" value="更新して次へ" name="btnNextUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="moveNextUpdate();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<input type="button" value="更新" name="btnUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="update()">
		</td>
		<td NOWRAP>
			<input type="button" value="入力リセット" name="btnReset" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="reset()">
		</td>
		<td NOWRAP>
			<input type="button" value="全選択" name="btnAllSelect" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allSelect()">
		</td>
		<td NOWRAP>
			<input type="button" value="選択解除" name="btnAllClear" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allClear()">
		</td>
	</tr>
	</table>
	<!-- メニュー分類 -->
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td colspan="3" ALIGN="center">
			<font color="white">
				メニュー分類：<strong><% = xBunruiCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%>
				</select>
				 / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	<tr>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類ｺｰﾄﾞ</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類名称</font>
		</td>
	</tr>
<%
	xBunruiKbn = 0
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) <> xBunruiKbn then
			xBunruiKbn = CInt(xBunruiTbl(0,xIdx))
%>	<tr>
		<td NOWRAP colspan="3" ALIGN="left" BGCOLOR="<% = MASTER_TABLE_SUBFIELD %>">
			メニュー分類<% = xBunruiKbn %>
		</td>
	</tr>
<%
		end if
%>	<tr>
		<td>
			<input type="checkbox" name="chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>" value="true" <% = xBunruiTbl(3,xIdx) %>>
		</td>
		<td>
			<% = xBunruiTbl(1,xIdx) %>
		</td>
		<td>
			<% = xBunruiTbl(2,xIdx) %>
		</td>
	</tr>
<%
	next
%>
	</table>
	<br>
	<input type="hidden" name="ShiteiType" value="menu">
	<input type="hidden" name="DispMenu" value="<% =agintDispMenu %>">
	<input type="hidden" name="TengyoCd" value="<% =aglngTengyoCd %>">
	<input type="hidden" name="MenuCode" value="<% =aplngMenuCode %>">
	<input type="hidden" name="HyoujiKensu" value="<% =agintHyoujiKensu %>">
	<input type="hidden" name="MenuKbn" value="<% =agintMenuKbn %>">
	<input type="hidden" name="BunruiKbn" value="<% =apintBunruiKbn %>">
	<input type="hidden" name="BunruiCdFrom" value="<% =aplngBunruiCdFrom %>">
	<input type="hidden" name="BunruiCdTo" value="<% =aplngBunruiCdTo %>">
	<input type="hidden" name="BunruiNm" value="<% =apstrBunruiNm %>">
	<input type="hidden" name="HyoujiSelect" value="<% =agintHyoujiSelect %>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	<input type="hidden" name="hidCheckboxList1" value="<% =apCheckboxList(0) %>">
	<input type="hidden" name="hidCheckboxList2" value="<% =apCheckboxList(1) %>">
	</form>
	</center>
</body>
</html>

<%
end sub


Sub asDisplayMsgMenu(aplngMenuCode,apintBunruiKbn,aplngBunruiCdFrom,aplngBunruiCdTo,apstrBunruiNm,xRcdNumber)
'************************************************************************
'*  関数名      : asDisplayMsgMenu()
'*  版数        : 001
'*  機能概要    : 更新成功表示HTML文作成
'*  引数        : 戻り用パラメタ
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong>更新を完了しました</strong></font>
<%'	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai">
'	<input type="hidden" name="ShiteiType" value="menu">
'	<input type="hidden" name="DispMenu" value="% =agintDispMenu %">
'	<input type="hidden" name="TengyoCd" value="% =aglngTengyoCd %">
'	<input type="hidden" name="MenuCode" value="% =aplngMenuCode %">
'	<input type="hidden" name="HyoujiKensu" value="% =agintHyoujiKensu %">
'	<input type="hidden" name="MenuKbn" value="% =agintMenuKbn %">
'	<input type="hidden" name="BunruiKbn" value="% =apintBunruiKbn %">
'	<input type="hidden" name="BunruiCdFrom" value="% =aplngBunruiCdFrom %">
'	<input type="hidden" name="BunruiCdTo" value="% =aplngBunruiCdTo %">
'	<input type="hidden" name="BunruiNm" value="% =apstrBunruiNm %">
'	<input type="hidden" name="HyoujiSelect" value="% =agintHyoujiSelect %">
'	<input type="hidden" name="hidKensakuHoukou" value="1">
'	<input type="hidden" name="hidRcdNumber" value="% =xRcdNumber %">
'	<input type="hidden" name="hidCheckboxList1" value="">
'	<input type="hidden" name="hidCheckboxList2" value="">
'	<input type="submit" value="戻る" name="btnReturn" style="HEIGHT: 25px; WIDTH: 100px">
'	</form>
%>		</td>
	</tr>
	</table>
</body>
</html>
<%
End sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　店舗メニューから起動時用の処理　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asMeisaiTenMenuHtml()
'************************************************************************
'*  関数名      : Sub asMeisaiTenMenuHtml()
'*  版数        : 001
'*  機能概要    : メニューに対する分類指定のHTML文作成（店舗メニューから起動）
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintBunruiKbn		'分類区分
Dim aplngMenuCode		'メニューCD
Dim apstrSelect1Nm		'メニュー分類1セレクトボックス名称
Dim apstrSelect2Nm		'メニュー分類2セレクトボックス名称
Dim xKeyCD				'KeyCD
Dim xIdx			'一時INDEX
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
Dim xBunruiCount	'メニュー分類レコード数(OUT)
Dim xBunruiTbl()	'メニュー分類格納テーブル(OUT)
Dim xBunruiKbn		'一時分類区分
	' メニューCD
	aplngMenuCode = request("MenuCode")
	' 分類区分
	apintBunruiKbn = afGetRequestInt("BunruiKbn", 0, 2)
	' メニュー分類1セレクトボックス名称
	apstrSelect1Nm = Request("select1")
	' メニュー分類2セレクトボックス名称
	apstrSelect2Nm = Request("select2")
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
	if agintMenuKbn <> 1 and agintDispMenu = 1 then 
		'分類設定区分:店舗でない & 表示メニュー:店舗ﾒﾆｭｰ ⇒ 店舗CDから業態CDを取得
		if Not(afGetGyotaiCd4Tenpo(aglngTengyoCd,xKeyCD,False)) then
			call cfCloseDatabase
			exit sub
		end if
	else
		xKeyCD = aglngTengyoCd
	end if
	
	' [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称]データを取得
	'SQL文
	if aplngMenuCode = "" then
		xSql = "SELECT [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称],'' AS CHECKED FROM [M_ﾒﾆｭｰ分類]"
	else
		xSql = "SELECT [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称],ISNULL(CHECKED, '') AS CHECKED FROM [M_ﾒﾆｭｰ分類]"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "(SELECT [ﾒﾆｭｰ分類区分] AS KUBUN, [ﾒﾆｭｰ分類CD] AS CODE, 'checked' AS CHECKED FROM [M_ﾒﾆｭｰ分類選択]"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND Key区分 = " & agintMenuKbn
		xSql = xSql & " AND KeyCD = " & xKeyCD
		xSql = xSql & " AND [ﾒﾆｭｰCD] = '" & aplngMenuCode & "'"
		xSql = xSql & ") AS [W_分類選択]"
		xSql = xSql & " ON [ﾒﾆｭｰ分類区分] = KUBUN AND [ﾒﾆｭｰ分類CD] = CODE"
	end if
	xSql = xSql & " "
	xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd
	if apintBunruiKbn <> 0 then
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
	end if
	xSql = xSql & " ORDER BY [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD]"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xBunruiCount,xBunruiTbl,False)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(210)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(211)
		call cfCloseDatabase
		exit sub
	end select
	
	' DB接続解除
	call cfCloseDatabase
%>
<SCRIPT Language="JavaScript">
<!--
	var select1 = window.opener.<%=apstrSelect1Nm%>;
	var select2 = window.opener.<%=apstrSelect2Nm%>;
	var noSelect1 = false;
	var noSelect2 = false;
//ロード時処理
function onloadFunction() {
	select1.disabled = true;
	select2.disabled = true;
	getOpenerSetting();
}
//アンロード時処理
function onunloadFunction() {
	select1.disabled = false
	select2.disabled = false
}
//更新
function update() {
	var apBunruiCd;
	noSelect1 = true;
	noSelect2 = true;
	for (idx=0; idx < select1.length; idx++) {
		apBunruiCd = select1.options[idx].value;
		if (apBunruiCd == 'NOSELECT') {
			select1.options[idx].selected = false;
		} else {
			select1.options[idx].selected = getCheckBox(1,apBunruiCd);
			if (noSelect1) {
				if (select1.options[idx].selected) {
					noSelect1 = false;
				}
			}
		}
	}
	if (noSelect1) {
		select1.options[0].selected = true;
	}
	for (idx=0; idx < select2.length; idx++) {
		apBunruiCd = select2.options[idx].value;
		if (apBunruiCd == 'NOSELECT') {
			select2.options[idx].selected = false;
		} else {
			select2.options[idx].selected = getCheckBox(2,apBunruiCd);
			if (noSelect2) {
				if (select2.options[idx].selected) {
					noSelect2 = false;
				}
			}
		}
	}
	if (noSelect2) {
		select2.options[0].selected = true;
	}
	select1.disabled = false
	select2.disabled = false
	top.window.close();
}
//全選択
function allSelect() {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
%>	frmSelect.chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>.checked = true;
<%
	next
%>
}
//選択解除
function allClear() {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
%>	frmSelect.chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>.checked = false;
<%
	next
%>
}
//ウィンドウクローズ処理
function closeFunction() {
	select1.disabled = false
	select2.disabled = false
	top.window.close();
}
// 呼び出し元設定の取得
function getOpenerSetting() {
	var apBunruiCd;
	for (idx=0; idx < select1.length; idx++) {
		apBunruiCd = select1.options[idx].value;
		if (apBunruiCd == 'NOSELECT') {
			noSelect1 = select1.options[idx].selected;
		} else {
<%
	if agintMenuKbn = 2 then
%>			if (!noSelect1) {
<%
	else
%>			if (noSelect1) {
				changeCheckBox(1,apBunruiCd,false);
			} else {
<%
	end if
%>				changeCheckBox(1,apBunruiCd,select1.options[idx].selected);
			}
		}
	}
	for (idx=0; idx < select2.length; idx++) {
		apBunruiCd = select2.options[idx].value;
		if (apBunruiCd == 'NOSELECT') {
			noSelect2 = select2.options[idx].selected;
		} else {
<%
	if agintMenuKbn = 2 then
%>			if (!noSelect2) {
<%
	else
%>			if (noSelect2) {
				changeCheckBox(2,apBunruiCd,false);
			} else {
<%
	end if
%>				changeCheckBox(2,apBunruiCd,select2.options[idx].selected);
			}
		}
	}
}
//チェックボックスの設定切り替え
function changeCheckBox(apKbn,apBunruiCd,apFlg) {
	if (apKbn == 1) {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) = 1 then
%>		if (apBunruiCd == <% = xBunruiTbl(1,xIdx) %>) {
			frmSelect.chkSelect_1_<% = xBunruiTbl(1,xIdx) %>.checked = apFlg;
		}
<%
		end if
	next
%>
	} else {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) = 2 then
%>		if (apBunruiCd == <% = xBunruiTbl(1,xIdx) %>) {
			frmSelect.chkSelect_2_<% = xBunruiTbl(1,xIdx) %>.checked = apFlg;
		}
<%
		end if
	next
%>
	}
}
//チェックボックス設定取得
function getCheckBox(apKbn,apBunruiCd) {
	if (apKbn == 1) {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) = 1 then
%>		if (apBunruiCd == <% = xBunruiTbl(1,xIdx) %>) {
			return frmSelect.chkSelect_1_<% = xBunruiTbl(1,xIdx) %>.checked;
		}
<%
		end if
	next
%>
	} else {
<%
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) = 2 then
%>		if (apBunruiCd == <% = xBunruiTbl(1,xIdx) %>) {
			return frmSelect.chkSelect_2_<% = xBunruiTbl(1,xIdx) %>.checked;
		}
<%
		end if
	next
%>
	}
	return false;
}
-->
</SCRIPT>
<body onload="onloadFunction()" onunload="onunloadFunction()">
	<center>
	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="530px" height="100%">
	<tr><td>
	<div id="Layer_Top" style="width:520px; height:45px; z-index:1; left:5px; top: 5px;overflow: hidden;" >
	<!-- ボタン群 -->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
			<input type="button" value="更新" name="btnUpdate" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="update()">
		</td>
		<td NOWRAP>
			<input type="button" value="入力リセット" name="btnReset" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="reset();getOpenerSetting();">
		</td>
		<td NOWRAP>
			<input type="button" value="全選択" name="btnAllSelect" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allSelect()">
		</td>
		<td NOWRAP>
			<input type="button" value="選択解除" name="btnAllClear" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="allClear()">
		</td>
		<td NOWRAP>
			<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick="closeFunction()">
		</td>
	</tr>
	</table>
	<!-- メニュー分類ヘッダ -->
	<table WIDTH="512px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類ｺｰﾄﾞ</font>
		</td>
		<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分類名称</font>
		</td>
	</tr>
	</table>
	</div>
	<div id="Layer_Buttom" style="position:static; width:100%; height:80%; z-index:1; left:5px; top: 5px;overflow: auto;">
	<!-- メニュー分類 -->
	<table WIDTH="512px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
<%
	xBunruiKbn = 0
	for xIdx = 0 to UBound(xBunruiTbl,2)
		if CInt(xBunruiTbl(0,xIdx)) <> xBunruiKbn then
			xBunruiKbn = CInt(xBunruiTbl(0,xIdx))
%>	<tr>
		<td NOWRAP colspan="3" ALIGN="left" BGCOLOR="<% = MASTER_TABLE_SUBFIELD %>">
			メニュー分類<% = xBunruiKbn %>
		</td>
	</tr>
<%
		end if
%>	<tr>
		<td>
			<input type="checkbox" name="chkSelect_<% = xBunruiTbl(0,xIdx) %>_<% = xBunruiTbl(1,xIdx) %>" value="true" <% = xBunruiTbl(3,xIdx) %>>
		</td>
		<td>
			<% = xBunruiTbl(1,xIdx) %>
		</td>
		<td>
			<% = xBunruiTbl(2,xIdx) %>
		</td>
	</tr>
<%
	next
%>
	</table>
	</div>
	</td>
	</tr>
	</table>
	</form>
	</center>
</body>
</html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　共通　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
Dim xInt
	if IsNumeric(Request(xRequestKey)) then
		xInt = CInt(Request(xRequestKey))
		if IsNumeric(Request(xMinInt)) then
			if xInt < xMinInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		if IsNumeric(Request(xMaxInt)) then
			if xInt > xMaxInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		afGetRequestInt = xInt
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function

function afGetRequestLng(xRequestKey)
	if IsNumeric(Request(xRequestKey)) then
		afGetRequestLng = CLng(Request(xRequestKey))
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "不正データです。"
	case 100, 210, 220
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 101, 211, 221
		apstrMsg = "検索結果がありませんでした。"
	case 102, 212, 222
		apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case 230, 240
		apstrMsg = "データ更新エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub
%>

