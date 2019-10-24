<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

'レポート用変数
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: レポートのプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/08/27 Ver 001 版数を001とする  by 山村
'*  更新履歴　　  : 2006/09/15 Rev6.9.15 棚卸一覧表と棚卸金額が異なる不具合に対応 by 安倍
'*  更新履歴　    : 2009/03/31 Rev 9.3.31 棚卸Fに"0"データ行のみの場合、出力エラーとなるバグ修正　by M.Iiduka
'*  更新履歴　    : 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'*  　　　　	  : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

//-->
</script>
<%
'共通変数
Dim apFranchiSerCd			'FCｻﾞｰCD
Dim aplngKigyoCd			'所属企業コード
Dim apstrTenpoCd			'店舗コード
Dim apstrDateFrom			'検索年月日FROM
Dim apstrDateTo				'検索年月日TO
Dim apintJyoken				'検索条件
Dim apintTanni              '出力単位
Dim apstrSessionID			'SESSIONID   
Dim apstrSysDate			'ｼｽﾃﾑ日付

'企業単位変数
Dim apselKigyoCd			'処理企業CD
Dim apselKigyoNm			'処理企業名称
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apintKessanD			'決算日
Dim apstrTankaKbn           '単価計算区分(0:最終仕入単価,1:平均単価)
Dim apintTankaKbn			'単価表示区分(0:本部単価,1:店舗単価)
Dim apstrField				'金額名称(0:本部単価,1:店舗単価)
Dim apstrSimeYM				'在庫締年月
Dim apstrZenTanaDate		'集計対象期間FROM（前回棚卸日）
Dim apstrLastTanaDate		'集計対象期間TO（今回棚卸日）
Dim apDataFlg				'データ有無ﾌﾗｸﾞ

Dim aglngMeisaiCnt				'ﾃﾞｰﾀ保存件数
Dim agstrMeisaiTbl()			'ﾃﾞｰﾀ格納文字列

Dim agstrProcId             'プログラムID


Dim agintTenpoData				'店舗選択ﾃﾞｰﾀ

Dim agintTenpoKbn				'店舗区分

	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'*  　　　　  : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
Dim xKigyoData()	'処理対象企業
Dim xIdx			'ｲﾝﾃﾞｯｸｽ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'プログラムID
	agstrProcId = SESSION("PROCID")
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	Server.ScriptTimeout=180
	'ｾｯｼｮﾝID、WK作成日時    
    apstrSessionID	= session.SessionID     'セッションID   
	apstrSysDate = cfSetDatetime()			'システム日付

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	
	apDataFlg=false
	
	aplngKigyoCd = Session("WK_ComCD")			'企業CD(自企業)
	
	apFranchiSerCd = Request("selFranchiser")	'企業CD(FCｻﾞｰ)
	
	select case agstrProcId
	case "GGR240"           '通常時
		apFranchiSerCd = aplngKigyoCd
		if Session("Wk_ComType")="4" then
			apintTankaKbn = 1						'店舗単価表示
			apstrField="店舗仕入金額"
		else
			apintTankaKbn = 0						'本部単価表示
			apstrField="店舗仕入金額"
'			apstrField="仕入金額"
		end if		 
	Case "GGR241","GGR242","GGR243"	'FCジー・ザー・SVR
		apintTankaKbn = 1						'店舗単価表示
		apstrField="店舗仕入金額"
	end select
	
	apstrTenpoCd = Request("selTenpo")		'店舗CD
	if apstrTenpoCd<>"NOSELECT" then
		apstrTenpoCd=Right(apstrTenpoCd,4)
	end if
	
	'対象年月日From・To
	apstrDateFrom = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month") & "/" & Request("TaisyoFrom_Day")
	apstrDateTo = Request("TaisyoTo_Year") & "/" & Request("TaisyoTo_Month") & "/" &Request("TaisyoTo_Day")		
	'検索条件
    apintJyoken = Request("radKensakuJyoken")
	'出力単位
    apintTanni = Request("radTanni")
		
	'企業情報取得
	if afGetKigyo(xKigyoData) = false then Exit Sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	for xIdx=0 to Ubound(xKigyoData,2)
		apselKigyoCd   = xKigyoData(0,xIdx)
		apselKigyoNm   = xKigyoData(1,xIdx)
		apintKessanD   = xKigyoData(2,xIdx)
		apintGetudoFlg = xKigyoData(3,xIdx)
		if xKigyoData(4,xIdx)="0" then
			if apintTankaKbn = 1 then
'' chg-sta 2006/09/15 by Abe
				apstrTankaKbn  = "当月末最終仕入単価"
''				apstrTankaKbn  = "当月末最終仕入出庫単価"
'' chg-end 2006/09/15 by Abe
			else
'' chg-sta 2006/09/15 by Abe
				apstrTankaKbn  = "当月末最終仕入単価"
''				apstrTankaKbn  = "当月末最終仕入出庫単価"
'' chg-end 2006/09/15 by Abe
'				apstrTankaKbn  = "当月末本部最終仕入出庫単価"
			end if
		else
			if apintTankaKbn = 1 then
				apstrTankaKbn = "当月末月別総平均単価"
			else
				apstrTankaKbn = "当月末月別総平均単価"
'				apstrTankaKbn = "当月末本部月別総平均単価"
			end if
		end if
		apstrSimeYM    = xKigyoData(5,xIdx)
		'WKファイル作成
		if afMkWkData = false then Exit Sub
	next
	
	'総合計ワーク作成
	if afMkWkTotalData = false then Exit Sub
	
	if Not(apDataFlg) then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if
	
	'レポート出力
	if afOpenRpt = false then Exit Sub
	
end sub
%>

<%
function afGetKigyo(xpArray())
'************************************************************************
'*  関数名　　: function afGetKigyo(xpArray) 
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: xpArray()
'*  戻り値　　: xpArray()
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTenpoCd
Dim xKigyo
Dim xIdx

	afGetKigyo = false	'初期化
	
	xSql = " SELECT M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月 FROM M_企業"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 

	if CStr(Request("selKigyo")) <> "0" and CStr(Request("selKigyo")) <> "" then
		xSql = xSql & " WHERE M_企業.企業CD =" & Request("selKigyo")
	else
	
		'対象の全企業CD+店舗CDを8桁+4桁ﾌｫｰﾏｯﾄして格納
		select case agstrProcId
		Case "GGR240"           '通常時
			xSql = xSql & " WHERE M_企業.企業CD =" & apFranchiSerCd
			 
		Case "GGR241"  'FCｼﾞｰ
			xKigyo = " SELECT 企業CD FROM M_店舗 "
			xKigyo = xKigyo & " WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd
			xKigyo = xKigyo & " GROUP BY 企業CD"
					
			if CStr(Request("selTenpo")) <> "0" and CStr(Request("selTenpo")) <> "NOSELECT" then
				xSql = xSql & " WHERE M_企業.企業CD IN (" & left(Request("selTenpo"),8) & ") "
			else
				xSql = xSql & " WHERE M_企業.企業CD IN (" & xKigyo & ") "
			end if
					
		Case "GGR242"  'FCｻﾞｰ
			xKigyo = " SELECT 企業CD FROM M_店舗 "
			xKigyo = xKigyo & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR 企業CD=" & aplngKigyoCd  
			xKigyo = xKigyo & " GROUP BY 企業CD"
					
			if CStr(Request("selTenpo")) <> "0" and CStr(Request("selTenpo")) <> "NOSELECT" then
				xSql = xSql & " WHERE M_企業.企業CD IN (" & left(Request("selTenpo"),8) & ") "
			else
				xSql = xSql & " WHERE M_企業.企業CD IN (" & xKigyo & ") "
			end if
					
		Case "GGR243"  'SVR
			xKigyo = " SELECT M_店舗.企業CD FROM M_店舗 "
			xKigyo = xKigyo & " INNER JOIN"
			xKigyo = xKigyo & "       M_SVR担当店舗"
			xKigyo = xKigyo & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xKigyo = xKigyo & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xKigyo = xKigyo & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd
			xKigyo = xKigyo & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonId") & "'"
			xKigyo = xKigyo & " GROUP BY M_店舗.企業CD"
			
			if CStr(Request("selTenpo")) <> "0" and CStr(Request("selTenpo")) <> "NOSELECT" then
				xSql = xSql & " WHERE M_企業.企業CD IN (" & left(Request("selTenpo"),8) & ") "
			else
				xSql = xSql & " WHERE M_企業.企業CD IN (" & xKigyo & ") "
			end if
		
		end select	
		
	end if
	
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月" 
	xSql = xSql & " ORDER BY 1" 
	
	xResult = cfMkArraySearchData(xSql,xTemp,xpArray,false)		
	select case xResult
	case SQL_SUCCESS
		afGetKigyo = true	'戻値セット
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number,"afGetKigyo(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		call asErrorHTML(xResult)
	case else
	'データ無し
		call asErrorHTML(xResult)
	end select

end function
%>

<%
function afMkWkData()
'************************************************************************
'*  関数名　　: function afMkWkData() 
'*  版数　　　: 001
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'*  　　　　  : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
Dim xZenTanaGetudo
Dim xLastTanaGetudo
Dim xSql
Dim xDaibunrui
Dim xTanni
Dim xTenpoMSQL
Dim xShime
Dim xTemp
Dim xResult
Dim xTenpo()
Dim xIdx
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

	on error resume next
	
	afMkWkData = false		'初期化
	
	'棚卸集計期間取得
	select case afGetTanaDate() 
	case SQL_NG
		exit function
	case SQL_DATA_NONE
		afMkWkData = true		'戻り値ｾｯﾄ
		exit function
	end select
	
	'前回棚卸日の月度を取得
	call csGetGetudo(apstrZenTanaDate,apintKessanD,apintGetudoFlg,xZenTanaGetudo)
	'最終棚卸日の月度を取得
	call csGetGetudo(apstrLastTanaDate,apintKessanD,apintGetudoFlg,xLastTanaGetudo)
	'最終在庫締日を取得
	call csGetGetudoDate(apstrSimeYM,apintKessanD,apintGetudoFlg,xTemp,xShime)

	if cstr(apintJyoken)="1" then
		xDaibunrui=",大分類CD"
	else
		xDaibunrui=",0 AS 大分類CD"
	end if
	
	'店舗単位でのループ
	if apstrTenpoCd="NOSELECT" then
		
		select case agstrProcId	
		Case "GGR240"  '通常
			xSql = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd	 
		Case "GGR241"  'FCｼﾞｰ
			xSql = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & apselKigyoCd
			xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & aplngKigyoCd
		Case "GGR242"  'FCｻﾞｰ
			if CStr(apselKigyoCd) = CStr(aplngKigyoCd)  then
				xSql = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd
			else
				xSql = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & apselKigyoCd
				xSql = xSql & " AND FCｻﾞｰ企業CD=" & aplngKigyoCd
			end if
		Case "GGR243"  'SVR
			xSql = " SELECT M_店舗.店舗CD FROM M_店舗 "
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_SVR担当店舗"
			xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonId") & "'"
			xSql = xSql & "   AND M_SVR担当店舗.企業CD = " & apselKigyoCd
		end select		
		
	else
		xSql = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & apselKigyoCd & " AND 店舗CD=" & apstrTenpoCd
	end if
	
	xResult = cfMkArraySearchData(xSql,xTemp,xTenpo,false)		
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		call asErrorHTML(xResult)
	case SQL_DATA_NONE
	'データ無し、エラー処理
		call asErrorHTML(xResult)
	end select

	for xIdx=0 to Ubound(xTenpo,2)
		
		'----------------------------------------------
		'　帳票表示設定を取得
		'----------------------------------------------
		If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrProcId)
			exit function
		End If
		
		xSql = " INSERT INTO SVG_棚卸集計表 ("
		xSql = xSql & " SESSIONID, 作成日時"
		xSql = xSql & ", 企業CD"
		xSql = xSql & ", 企業CDL"
		xSql = xSql & ", 企業名称L"
		xSql = xSql & ", 店舗CD"
		xSql = xSql & ", 店舗名称"
		xSql = xSql & ", 企業名称R"
		xSql = xSql & ", 大分類CD,大分類名称"
		xSql = xSql & ", 部門CD,部門名称"
		xSql = xSql & ", 前回棚卸金額,今回棚卸金額,仕入入庫金額,振替入庫金額,売上出庫金額"
		xSql = xSql & ", 入力出庫金額,振替出庫金額,廃棄出庫金額"
		xSql = xSql & ", 前回棚卸日,今回棚卸日)"
	
		xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & "     , WK_TBL.企業CD"
		xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSql = xSql & "     , WK_TBL.店舗CD"
		xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
		xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"		
		xSql = xSql & ",WK_TBL.大分類CD,IsNull(M_大分類.大分類名称,'')"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",WK_TBL.部門CD,IsNull(WK_TBL.部門名称,'') "
		else
			xSql = xSql & ",9999 AS 部門CD,'' AS 部門名称"
		end if
		xSql = xSql & ",SUM(IsNull(TBL_前回棚卸.前回棚卸金額,0))"
		xSql = xSql & ",SUM(IsNull(TBL_今回棚卸.今回棚卸金額,0))"
		xSql = xSql & ",0,SUM(IsNull(TBL_振替入庫.振替金額,0))"
		xSql = xSql & ",SUM(IsNull(TBL_売上出庫.売上出庫金額,0)),SUM(IsNull(TBL_入力出庫.入力出庫金額,0)),SUM(IsNull(TBL_振替出庫.振替金額,0)),SUM(IsNull(TBL_廃棄出庫.廃棄金額,0))"
		xSql = xSql & ",'" & apstrZenTanaDate & "','" & apstrLastTanaDate & "'"
		xSql = xSql & " FROM"

		'ﾒｲﾝﾃｰﾌﾞﾙ(WK_TBL)
		if cstr(apintTanni)="1" then
			xSql = xSql & "(SELECT WK_TBLSUB.企業CD,WK_TBLSUB.店舗CD,WK_TBLSUB.大分類CD,WK_TBLSUB.企業食材CD"
			xSql = xSql & "		,M_部門.部門CD,M_部門.部門名称 "
			xSql = xSql & "FROM "		
			xSql = xSql & " (SELECT M_企業食材.企業CD," & xTenpo(0,xIdx) & ".店舗CD" & xDaibunrui & ",M_企業食材.企業食材CD"
			xSql = xSql &  " FROM M_企業食材"
			xSql = xSql &  " WHERE M_企業食材.企業CD=" & apselKigyoCd 
			xSql = xSql & " GROUP BY M_企業食材.企業CD,M_企業食材.企業食材CD "
			if cstr(apintJyoken)="1" then
				xSql = xSql & ",大分類CD"
			end if
			xSql = xSql & " ) WK_TBLSUB "
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門"
			xSql = xSql &          " UNION SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗 WHERE 企業CD=" & apselKigyoCd & ") M_部門 "
			xSql = xSql & " ON WK_TBLSUB.企業CD=M_部門.企業CD  AND WK_TBLSUB.店舗CD=M_部門.店舗CD"			
		else
			xSql = xSql & " (SELECT M_企業食材.企業CD," & xTenpo(0,xIdx) & ".店舗CD" & xDaibunrui & ",M_企業食材.企業食材CD"
			xSql = xSql &  " FROM M_企業食材"
			xSql = xSql &  " WHERE M_企業食材.企業CD=" & apselKigyoCd 
			xSql = xSql & " GROUP BY M_企業食材.企業CD,M_企業食材.企業食材CD"
			if cstr(apintJyoken)="1" then
				xSql = xSql & ",大分類CD"
			end if
		end if
		xSql = xSql & ") WK_TBL"
		xSql = xSql & xstrJoinSql
		
		'今回棚卸金額(TBL_今回棚卸)
		xSql = xSql & " LEFT JOIN (SELECT G_棚卸F.企業CD,G_棚卸F.店舗CD,G_棚卸F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_棚卸F.部門CD"
		end if
		if xLastTanaGetudo<=apstrSimeYM  then
			xSql = xSql & ",round(SUM(TBL_今回棚卸単価.今回単価*G_棚卸F.棚卸数), 0) 今回棚卸金額"
		else
			xSql = xSql & ",SUM(G_棚卸F.棚卸金額) 今回棚卸金額"
		end if
		xSql = xSql & " FROM G_棚卸F"
		if xZenTanaGetudo<=apstrSimeYM then
			'今回棚卸単価(TBL_今回棚卸単価)
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTankaKbn & " AS 今回単価 FROM G_在庫履歴F"
			xSql = xSql & "            WHERE 企業CD=" & apselKigyoCd 
			xSql = xSql & " AND 店舗CD=" & xTenpo(0,xIdx) 
			xSql = xSql & " AND 年月='" & xLastTanaGetudo & "') TBL_今回棚卸単価"
			xSql = xSql & " ON  G_棚卸F.企業CD=TBL_今回棚卸単価.企業CD"
			xSql = xSql & " AND G_棚卸F.店舗CD=TBL_今回棚卸単価.店舗CD"
			xSql = xSql & " AND G_棚卸F.部門CD=TBL_今回棚卸単価.部門CD"
			xSql = xSql & " AND G_棚卸F.企業食材CD=TBL_今回棚卸単価.企業食材CD"
		end if
		xSql = xSql & " WHERE G_棚卸F.企業CD=" & apselKigyoCd & " AND G_棚卸F.年月日='" & apstrLastTanaDate & "'" 
		xSql = xSql & " AND G_棚卸F.店舗CD=" & xTenpo(0,xIdx) 
		xSql = xSql & " GROUP BY G_棚卸F.企業CD,G_棚卸F.店舗CD,G_棚卸F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_棚卸F.部門CD"
		end if
		xSql = xSql & " ) TBL_今回棚卸"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_今回棚卸.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_今回棚卸.店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_今回棚卸.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_今回棚卸.部門CD"
		end if
		
		'前回棚卸金額(TBL_前回棚卸)
		xSql = xSql & " LEFT JOIN (SELECT G_棚卸F.企業CD,G_棚卸F.店舗CD,G_棚卸F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_棚卸F.部門CD"
		end if
		if xZenTanaGetudo<=apstrSimeYM  then
			xSql = xSql & ",round(SUM(TBL_前回棚卸単価.前回単価*G_棚卸F.棚卸数),0) 前回棚卸金額"
		else
			xSql = xSql & ",SUM(G_棚卸F.棚卸金額) 前回棚卸金額"
		end if
		xSql = xSql & " FROM G_棚卸F"
		if xZenTanaGetudo<=apstrSimeYM  then
			'前回棚卸単価(TBL_前回棚卸単価)
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTankaKbn & " AS 前回単価 FROM G_在庫履歴F"
			xSql = xSql & "            WHERE 企業CD=" & apselKigyoCd 
			xSql = xSql & " AND 店舗CD=" & xTenpo(0,xIdx)
			xSql = xSql & " AND 年月='" & xZenTanaGetudo & "') TBL_前回棚卸単価"
			xSql = xSql & " ON  G_棚卸F.企業CD=TBL_前回棚卸単価.企業CD"
			xSql = xSql & " AND G_棚卸F.店舗CD=TBL_前回棚卸単価.店舗CD"
			xSql = xSql & " AND G_棚卸F.部門CD=TBL_前回棚卸単価.部門CD"
			xSql = xSql & " AND G_棚卸F.企業食材CD=TBL_前回棚卸単価.企業食材CD"
		end if
		xSql = xSql & "            WHERE G_棚卸F.企業CD=" & apselKigyoCd & " AND G_棚卸F.年月日='" & apstrZenTanaDate & "'" 
		xSql = xSql & " AND G_棚卸F.店舗CD=" & xTenpo(0,xIdx)
		xSql = xSql & "            GROUP BY G_棚卸F.企業CD,G_棚卸F.店舗CD,G_棚卸F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_棚卸F.部門CD"
		end if
		xSql = xSql & "            ) TBL_前回棚卸"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_前回棚卸.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_前回棚卸.店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_前回棚卸.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_前回棚卸.部門CD"
		end if
		
		'振替入庫金額(TBL_振替入庫)
		xSql = xSql & " LEFT JOIN (SELECT G_振替F.企業CD,G_振替F.振替先店舗CD,G_振替F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_振替F.振替先部門CD"
		end if		
		xSql = xSql & " ,SUM(G_振替F.振替金額) 振替金額 FROM G_振替F"
		xSql = xSql & " WHERE G_振替F.企業CD=" & apselKigyoCd & " AND G_振替F.振替日<='" & apstrLastTanaDate & "' AND 振替日>'" & apstrZenTanaDate & "'" 
		xSql = xSql & " AND G_振替F.振替先店舗CD=" & xTenpo(0,xIdx) 
		xSql = xSql & " GROUP BY G_振替F.企業CD,G_振替F.振替先店舗CD,G_振替F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_振替F.振替先部門CD"
		end if
		xSql = xSql & " ) TBL_振替入庫"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_振替入庫.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_振替入庫.振替先店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_振替入庫.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_振替入庫.振替先部門CD"
		end if

		'売上出庫金額(TBL_売上出庫)
		xSql = xSql & " LEFT JOIN (SELECT G_売出庫F.企業CD,G_売出庫F.店舗CD,G_売出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_売出庫F.部門CD"
		end if
		xSql = xSql & ",SUM(CASE WHEN 出庫日>'" & xShime & "' THEN G_売出庫F.出庫金額"
		xSql = xSql & "     ELSE G_売出庫F.出庫数量*TBL_売上出庫単価.売上出庫単価 END) 売上出庫金額"
		xSql = xSql & "            FROM (SELECT * FROM G_出庫F WHERE G_出庫F.企業CD=" & apselKigyoCd 
		xSql = xSql & " AND G_出庫F.店舗CD=" & xTenpo(0,xIdx) 
		xSql = xSql & " AND 出庫区分=0"
		xSql = xSql & " AND 出庫日>'" & apstrZenTanaDate & "' AND 出庫日<='" & apstrLastTanaDate & "') G_売出庫F"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTankaKbn & " AS 売上出庫単価,年月 FROM G_在庫履歴F"
		xSql = xSql & "            WHERE 企業CD=" & apselKigyoCd 
		xSql = xSql & " AND 店舗CD=" & xTenpo(0,xIdx)
		xSql = xSql & " AND 年月<='" & xLastTanaGetudo & "' AND 年月>='" & xZenTanaGetudo & "') TBL_売上出庫単価"
		xSql = xSql & " ON  G_売出庫F.企業CD=TBL_売上出庫単価.企業CD"
		xSql = xSql & " AND G_売出庫F.店舗CD=TBL_売上出庫単価.店舗CD"
		xSql = xSql & " AND G_売出庫F.部門CD=TBL_売上出庫単価.部門CD"
		xSql = xSql & " AND G_売出庫F.企業食材CD=TBL_売上出庫単価.企業食材CD"
		if cint(apintKessanD)=99 then
			xSql = xSql & " AND LEFT(G_売出庫F.出庫日,7)=TBL_売上出庫単価.年月"
		else
			if cint(apintGetudoFlg)=0 then
				xSql = xSql & " AND CASE WHEN RIGHT(G_売出庫F.出庫日,2)>'" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_売出庫F.出庫日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,-1,G_売出庫F.出庫日),120),'-','/'),7) END=TBL_売上出庫単価.年月"
			else
				xSql = xSql & " AND CASE WHEN RIGHT(G_売出庫F.出庫日,2)<='" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_売出庫F.出庫日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,1,G_売出庫F.出庫日),120),'-','/'),7) END=TBL_売上出庫単価.年月"
			end if
		end if
		xSql = xSql & " GROUP BY G_売出庫F.企業CD,G_売出庫F.店舗CD,G_売出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_売出庫F.部門CD"
		end if
		xSql = xSql & " ) TBL_売上出庫"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_売上出庫.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_売上出庫.店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_売上出庫.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_売上出庫.部門CD"
		end if

		'入力出庫金額(TBL_入力出庫)
		xSql = xSql & " LEFT JOIN (SELECT G_入力出庫F.企業CD,G_入力出庫F.店舗CD,G_入力出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_入力出庫F.部門CD"
		end if
		xSql = xSql & ",SUM(CASE WHEN 出庫日>'" & xShime & "' THEN G_入力出庫F.出庫金額"
		xSql = xSql & "     ELSE G_入力出庫F.出庫数量*TBL_入力出庫単価.入力出庫単価 END) 入力出庫金額"
		xSql = xSql & "            FROM (SELECT * FROM G_出庫F WHERE G_出庫F.企業CD=" & apselKigyoCd 
		xSql = xSql & " AND G_出庫F.店舗CD=" & xTenpo(0,xIdx)	 
		xSql = xSql & " AND 出庫区分=1"
		xSql = xSql & " AND 出庫日>'" & apstrZenTanaDate & "' AND 出庫日<='" & apstrLastTanaDate & "') G_入力出庫F"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTankaKbn & " AS 入力出庫単価,年月 FROM G_在庫履歴F"
		xSql = xSql & "            WHERE 企業CD=" & apselKigyoCd 
		xSql = xSql & "			   AND 店舗CD=" & xTenpo(0,xIdx) 
		xSql = xSql & " AND 年月<='" & xLastTanaGetudo & "' AND 年月>='" & xZenTanaGetudo & "') TBL_入力出庫単価"
		xSql = xSql & " ON  G_入力出庫F.企業CD=TBL_入力出庫単価.企業CD"
		xSql = xSql & " AND G_入力出庫F.店舗CD=TBL_入力出庫単価.店舗CD"
		xSql = xSql & " AND G_入力出庫F.部門CD=TBL_入力出庫単価.部門CD"
		xSql = xSql & " AND G_入力出庫F.企業食材CD=TBL_入力出庫単価.企業食材CD"
		if cint(apintKessanD)=99 then
			xSql = xSql & " AND LEFT(G_入力出庫F.出庫日,7)=TBL_入力出庫単価.年月"
		else
			if cint(apintGetudoFlg)=0 then
				xSql = xSql & " AND CASE WHEN RIGHT(G_入力出庫F.出庫日,2)>'" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_入力出庫F.出庫日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,-1,G_入力出庫F.出庫日),120),'-','/'),7) END=TBL_入力出庫単価.年月"
			else
				xSql = xSql & " AND CASE WHEN RIGHT(G_入力出庫F.出庫日,2)<='" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_入力出庫F.出庫日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,1,G_入力出庫F.出庫日),120),'-','/'),7) END=TBL_入力出庫単価.年月"
			end if
		end if
		xSql = xSql & " GROUP BY G_入力出庫F.企業CD,G_入力出庫F.店舗CD,G_入力出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_入力出庫F.部門CD"
		end if
		xSql = xSql & " ) TBL_入力出庫"	
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_入力出庫.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_入力出庫.店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_入力出庫.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_入力出庫.部門CD"
		end if

		'振替出庫金額(TBL_振替出庫)
		xSql = xSql & " LEFT JOIN (SELECT G_振替F.企業CD,G_振替F.振替元店舗CD,G_振替F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_振替F.振替元部門CD"
		end if
		xSql = xSql & " ,SUM(G_振替F.振替金額) 振替金額 FROM G_振替F"
		xSql = xSql & " WHERE G_振替F.企業CD=" & apselKigyoCd & " AND G_振替F.振替日<='" & apstrLastTanaDate & "' AND 振替日>'" & apstrZenTanaDate & "'" 
		xSql = xSql & " AND G_振替F.振替元店舗CD=" & xTenpo(0,xIdx) 
		xSql = xSql & " GROUP BY G_振替F.企業CD,G_振替F.振替元店舗CD,G_振替F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_振替F.振替元部門CD"
		end if
		xSql = xSql & " ) TBL_振替出庫"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_振替出庫.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_振替出庫.振替元店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_振替出庫.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_振替出庫.振替元部門CD"
		end if

		'廃棄出庫金額(TBL_廃棄出庫)
		xSql = xSql & " LEFT JOIN (SELECT G_廃棄出庫F.企業CD,G_廃棄出庫F.店舗CD,G_廃棄出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_廃棄出庫F.部門CD"
		end if
		xSql = xSql & ",SUM(CASE WHEN 廃棄日>'" & xShime & "' THEN G_廃棄出庫F.廃棄金額"
		xSql = xSql & "     ELSE G_廃棄出庫F.廃棄数量*TBL_廃棄単価.廃棄単価 END) 廃棄金額"
		xSql = xSql & "            FROM (SELECT * FROM G_食材廃棄F WHERE G_食材廃棄F.企業CD=" & apselKigyoCd 
		xSql = xSql & " AND G_食材廃棄F.店舗CD=" & xTenpo(0,xIdx)
		'xSql = xSql & " AND 廃棄区分=1"
		xSql = xSql & " AND 廃棄日>'" & apstrZenTanaDate & "' AND 廃棄日<='" & apstrLastTanaDate & "') G_廃棄出庫F"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTankaKbn & " AS 廃棄単価,年月 FROM G_在庫履歴F"
		xSql = xSql & "            WHERE 企業CD=" & apselKigyoCd 
		xSql = xSql & " AND 店舗CD=" & xTenpo(0,xIdx)
		xSql = xSql & " AND 年月<='" & xLastTanaGetudo & "' AND 年月>='" & xZenTanaGetudo & "') TBL_廃棄単価"
		xSql = xSql & " ON  G_廃棄出庫F.企業CD=TBL_廃棄単価.企業CD"
		xSql = xSql & " AND G_廃棄出庫F.店舗CD=TBL_廃棄単価.店舗CD"
		xSql = xSql & " AND G_廃棄出庫F.部門CD=TBL_廃棄単価.部門CD"
		xSql = xSql & " AND G_廃棄出庫F.企業食材CD=TBL_廃棄単価.企業食材CD"
		if cint(apintKessanD)=99 then
			xSql = xSql & " AND LEFT(G_廃棄出庫F.廃棄日,7)=TBL_廃棄単価.年月"
		else
			if cint(apintGetudoFlg)=0 then
				xSql = xSql & " AND CASE WHEN RIGHT(G_廃棄出庫F.廃棄日,2)>'" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_廃棄出庫F.廃棄日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,-1,G_廃棄出庫F.廃棄日),120),'-','/'),7) END=TBL_廃棄単価.年月"
			else
				xSql = xSql & " AND CASE WHEN RIGHT(G_廃棄出庫F.廃棄日,2)<='" & cfZerofmt(apintKessanD,2) & "' THEN LEFT(G_廃棄出庫F.廃棄日,7) ELSE LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(M,1,G_廃棄出庫F.廃棄日),120),'-','/'),7) END=TBL_廃棄単価.年月"
			end if
		end if
		xSql = xSql & " GROUP BY G_廃棄出庫F.企業CD,G_廃棄出庫F.店舗CD,G_廃棄出庫F.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",G_廃棄出庫F.部門CD"
		end if
		xSql = xSql & " ) TBL_廃棄出庫"
		xSql = xSql & " ON  WK_TBL.企業CD=TBL_廃棄出庫.企業CD"
		xSql = xSql & " AND WK_TBL.店舗CD=TBL_廃棄出庫.店舗CD"
		xSql = xSql & " AND WK_TBL.企業食材CD=TBL_廃棄出庫.企業食材CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND WK_TBL.部門CD=TBL_廃棄出庫.部門CD"
		end if
		
		'大分類
		xSql = xSql & " LEFT JOIN M_大分類"
		xSql = xSql & "   ON WK_TBL.企業CD=M_大分類.企業CD"
		xSql = xSql & "  AND WK_TBL.大分類CD=M_大分類.大分類CD"
		
		xSql = xSql & " GROUP BY WK_TBL.企業CD,WK_TBL.店舗CD,WK_TBL.大分類CD,M_大分類.大分類名称"
		if CStr(xstrItemKigyoCD_L) <> "NULL" then
			xSql = xSql & "," & xstrItemKigyoCD_L
		end if
		if CStr(xstrItemKigyoNM_L) <> "NULL" then
			xSql = xSql & "," & xstrItemKigyoNM_L
		end if
		if CStr(xstrItemTenpoNM) <> "NULL" then
			xSql = xSql & "," & xstrItemTenpoNM
		end if
		if CStr(xstrItemKigyoDisp_R) <> "NULL" then
			xSql = xSql & "," & xstrItemKigyoDisp_R
		end if
		if cstr(apintTanni)="1" then
			xSql = xSql & ",WK_TBL.部門CD,WK_TBL.部門名称"
		end if

		xTemp=0
		objconn.commandTimeOut=60
		objconn.execute xSql,xTemp
		
		if err<>0 then 
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			call asErrorHTML(SQL_NG)
			exit function
		end if
		
		if cint(xTemp)>0 then
			apDataFlg=true
		end if
		
		'仕入入庫金額(TBL_仕入実績)
		xSql = "UPDATE SVG_棚卸集計表 SET"
		xSql = xSql & " 仕入入庫金額=IsNull(仕入金額,0)"
		xSql = xSql & " FROM SVG_棚卸集計表"
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & "      SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD"
		if cstr(apintJyoken)="1" then
			xSql = xSql & ",M_企業食材.大分類CD"
		else
			xSql = xSql & ",0 大分類CD"
		end if
		if cstr(apintTanni)="1" then
			xSql = xSql & ",S_仕入伝票HF.部門CD"
		end if
		xSql = xSql & "      ,SUM(CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票MF." & apstrField & " ELSE S_仕入伝票MF." & apstrField & " END) 仕入金額"
		xSql = xSql & "      FROM (SELECT * FROM S_仕入伝票HF"
		xSql = xSql & "            WHERE S_仕入伝票HF.企業CD=" & apselKigyoCd 
		xSql = xSql & "              AND S_仕入伝票HF.店舗CD=" & xTenpo(0,xIdx)
		xSql = xSql & "              AND 精算仕入日>'" & apstrZenTanaDate & "' AND 精算仕入日<='" & apstrLastTanaDate & "') S_仕入伝票HF"
		xSql = xSql & "      INNER JOIN S_仕入伝票MF ON S_仕入伝票HF.企業CD=S_仕入伝票MF.企業CD AND S_仕入伝票HF.企業伝票番号=S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "      LEFT JOIN M_企業食材 ON S_仕入伝票MF.企業CD=M_企業食材.企業CD AND S_仕入伝票MF.企業食材CD=M_企業食材.企業食材CD"
		xSql = xSql & " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD"
		if cstr(apintJyoken)="1" then
			xSql = xSql & ",大分類CD"
		end if
		if cstr(apintTanni)="1" then
			xSql = xSql & ",部門CD"
		end if
		xSql = xSql & ") TBL_仕入実績"
		xSql = xSql & " ON  SVG_棚卸集計表.企業CD=TBL_仕入実績.企業CD"
		xSql = xSql & " AND SVG_棚卸集計表.店舗CD=TBL_仕入実績.店舗CD"
		xSql = xSql & " AND SVG_棚卸集計表.大分類CD=TBL_仕入実績.大分類CD"
		if cstr(apintTanni)="1" then
			xSql = xSql & " AND SVG_棚卸集計表.部門CD=TBL_仕入実績.部門CD"
		end if
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "   AND SVG_棚卸集計表.企業CD=" & apselKigyoCd
		xSql = xSql & "   AND SVG_棚卸集計表.店舗CD=" & xTenpo(0,xIdx) 

		objconn.commandTimeOut=60
		objconn.execute xSql

		if err<>0 then 
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			call asErrorHTML(SQL_NG)
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	next
	
	afMkWkData = true		'戻り値ｾｯﾄ

end function
%>

<%
function afMkWkTotalData()
'************************************************************************
'*  関数名　　: function afMkWkTotalData() 
'*  版数　　　: 001
'*  機能概要　: WKファイル作成（総合計）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'*  　　　　  : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

	on error resume next
	
	afMkWkTotalData = false		'初期化
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrProcId)
		exit function
	End If
	
	'総合計ワーク作成(分類別・店舗単位・店舗"選択なし"の場合)
	if cstr(apintJyoken)="1" and cstr(apintTanni)="0" and apstrTenpoCd="NOSELECT" then
		xSql = " INSERT INTO SVG_棚卸集計表 ("
		xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称"
		xSql = xSql & ",大分類CD,大分類名称,部門CD,部門名称"
		xSql = xSql & ",前回棚卸金額,今回棚卸金額,仕入入庫金額,振替入庫金額,売上出庫金額,入力出庫金額,振替出庫金額,廃棄出庫金額"
		xSql = xSql & ",前回棚卸日,今回棚卸日)"
		xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & "     , 99999999"
		xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSql = xSql & "     , 9999,'総合計'"
		xSql = xSql & ",WK_TBL.大分類CD,WK_TBL.大分類名称"
		if cstr(apintTanni)="1" then
			xSql = xSql & ",部門CD,部門名称"
		else
			xSql = xSql & ",99999,''"
		end if
		xSql = xSql & ",SUM(前回棚卸金額),SUM(今回棚卸金額),SUM(仕入入庫金額),SUM(振替入庫金額) "
		xSql = xSql & ",SUM(売上出庫金額),SUM(入力出庫金額),SUM(振替出庫金額),SUM(廃棄出庫金額),前回棚卸日,今回棚卸日 "
		xSql = xSql & "FROM SVG_棚卸集計表 WK_TBL "
		xSql = xSql & xstrJoinSql
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
		xSql = xSql & " GROUP BY "
		
		xSql = xSql & "前回棚卸日,今回棚卸日,大分類CD,大分類名称 "
		if cstr(apintTanni)="1" then
			xSql = xSql & ",部門CD,部門名称"
		end if
		
		if CStr(xstrItemKigyoCD_L) <> "NULL" then
			xSql = xSql & "," & xstrItemKigyoCD_L & "," & xstrItemKigyoNM_L
		end if
		
		objconn.commandTimeOut=60
		objconn.execute xSql

		if err<>0 then 
			call csOutputLogTxt(Err.Number,"afMkWkTotalData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			call asErrorHTML(SQL_NG)
			exit function
		end if
		
	end if
	
	afMkWkTotalData = true		'戻り値ｾｯﾄ

end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/06 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2009/03/31 Rev 9.3.31 棚卸Fに"0"データ行のみの場合、出力エラーとなるバグ修正　by M.Iiduka
'*  　　　　  : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
Dim xSql			'SQL文
Dim xTemp
Dim xArray()
Dim xobjSvf		'帳票エンジン
	
	on error resume next
		
	xSql = " SELECT SVG_棚卸集計表.*,TBL_今回計.棚卸計 "
	'apstrDateFrom
	xSql = xSql & ",'" & LEFT(apstrDateFrom,4) & "年" & MID(apstrDateFrom,6,2) & "月" & RIGHT(apstrDateFrom,2) & "日　～　" 
	xSql = xSql & LEFT(apstrDateTo,4) & "年" & MID(apstrDateTo,6,2) & "月" & RIGHT(apstrDateTo,2) & "日' 年月日" 
	'店舗別
	if cstr(apintJyoken)="0" then
		if cstr(agstrProcId)="GGR243" then 'SVR
			xSql = xSql & ", RIGHT('0000'+ CONVERT(VARCHAR, SVG_棚卸集計表.企業CDL),8) 改ページキー"
		else
			xSql = xSql & ", RIGHT('0000'+ CONVERT(VARCHAR, SVG_棚卸集計表.企業CD),8) 改ページキー"
		end if
		xSql = xSql & ",'棚卸集計表(店舗別)' 帳票ﾀｲﾄﾙ"
	'分類別
	else
		xSql = xSql & ", RIGHT('0000'+ CONVERT(VARCHAR, SVG_棚卸集計表.企業CD),8)"
		xSql = xSql & "    + RIGHT('0000'+ CONVERT(VARCHAR, SVG_棚卸集計表.店舗CD), 4) 改ページキー"
		xSql = xSql & ",'棚卸集計表(分類別)' 帳票ﾀｲﾄﾙ"
	end if
	'店舗別／店舗単位
	if cstr(apintJyoken)="0" and cstr(apintTanni)="0" then
		xSql = xSql & ",'店舗名' 項目名"
	end if
	'店舗別／部門単位
	if cstr(apintJyoken)="0" and cstr(apintTanni)="1" then
		xSql = xSql & ",'店舗名／部門名' 項目名"
	end if
	'分類別／店舗単位
	if cstr(apintJyoken)="1" and cstr(apintTanni)="0" then
		xSql = xSql & ",'大分類名' 項目名"
	end if
	'分類別／部門単位
	if cstr(apintJyoken)="1" and cstr(apintTanni)="1" then
		xSql = xSql & ",'部門名／大分類名' 項目名"
	end if
	
	xSql = xSql & " FROM SVG_棚卸集計表"
	if cstr(apintJyoken)="1" then
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(今回棚卸金額) 棚卸計 FROM SVG_棚卸集計表"
		xSql = xSql & "            WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "            GROUP BY 企業CD,店舗CD) TBL_今回計"
		xSql = xSql & "  ON SVG_棚卸集計表.企業CD=TBL_今回計.企業CD"
		xSql = xSql & " AND SVG_棚卸集計表.店舗CD=TBL_今回計.店舗CD"
	else
		if cstr(agstrProcId)="GGR243" then
			xSql = xSql & " ,(SELECT SUM(今回棚卸金額) 棚卸計 FROM SVG_棚卸集計表"
			xSql = xSql & "  WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
			xSql = xSql & "  ) TBL_今回計"
		else
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,SUM(今回棚卸金額) 棚卸計 FROM SVG_棚卸集計表"
			xSql = xSql & "            WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
			xSql = xSql & "            GROUP BY 企業CD) TBL_今回計"
			xSql = xSql & "  ON SVG_棚卸集計表.企業CD=TBL_今回計.企業CD"
		end if
	end if
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql &   " AND (前回棚卸金額<> 0 OR 今回棚卸金額<>0 OR 仕入入庫金額<>0 OR 振替入庫金額<>0 OR 売上出庫金額<>0 OR 入力出庫金額<>0 OR 振替出庫金額<>0 OR 廃棄出庫金額<>0)"
	
	'店舗別／店舗単位
	if cstr(apintJyoken)="0" and cstr(apintTanni)="0" then
		xSql = xSql & " ORDER BY SVG_棚卸集計表.企業CD,SVG_棚卸集計表.店舗CD"
	end if
	'店舗別／部門単位
	if cstr(apintJyoken)="0" and cstr(apintTanni)="1" then
		xSql = xSql & " ORDER BY SVG_棚卸集計表.企業CD,SVG_棚卸集計表.店舗CD,SVG_棚卸集計表.部門CD"
	end if
	'分類別／店舗単位
	if cstr(apintJyoken)="1" and cstr(apintTanni)="0" then
		xSql = xSql & " ORDER BY SVG_棚卸集計表.企業CD,SVG_棚卸集計表.店舗CD,SVG_棚卸集計表.大分類CD"
	end if
	'分類別／部門単位
	if cstr(apintJyoken)="1" and cstr(apintTanni)="1" then
		xSql = xSql & " ORDER BY SVG_棚卸集計表.企業CD,SVG_棚卸集計表.店舗CD,SVG_棚卸集計表.部門CD,SVG_棚卸集計表.大分類CD"
	end if
	
	'取得結果0件の場合は出力処理をしない
	select case cfMkArraySearchData(xSql,xTemp,xArray,false)		
	case SQL_DATA_NONE
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'データ無し、エラー処理
		call csOutputLogTxt(Err.Number,"afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'店舗単位
	if cstr(apintTanni)="0" then
		xobjSvf.pLayoutFileName = "ggr240_1.xml"
	end if
	'部門単位
	if cstr(apintTanni)="1" then
		xobjSvf.pLayoutFileName = "ggr240_2.xml"
	end if
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		call cfSrchWriteEndLog(false,apstrSysDate)
	End If
%>
<script language="javascript">
<!--

ajPrevOn();

//-->
</script>	
<%
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆

	afOpenRpt = true

end function
%>

<%
function afGetTanaDate()
'************************************************************************
'*  関数名　　: function afGetTanaDate() 
'*  版数　　　: 001
'*  機能概要　: 今回、前回棚卸日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2009/07/24 Rev 9.7.16 前回棚卸日は(対象日-1日)に固定 by M.Iiduka
'************************************************************************
Dim xSql		'SQL文字列
Dim xTemp		'Temp
Dim xTmpData()	'Temp配列
Dim xResult
Dim xTenpoMSQL
Dim xTenpoCd
Dim xIdx
Dim xFlg
	
	'対象店舗CDを格納
	if CStr(Request("selTenpo")) = "0" or CStr(Request("selTenpo")) = "NOSELECT" then
		'店舗選択なしの場合	
		select case agstrProcId	
		Case "GGR241"  'FCｼﾞｰ
			xTenpoMSQL = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & apselKigyoCd
			xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & aplngKigyoCd
		Case "GGR242"  'FCｻﾞｰ
			if CStr(apselKigyoCd) = CStr(aplngKigyoCd)  then
				xTenpoMSQL = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd
			else
				xTenpoMSQL = " SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & apselKigyoCd
				xTenpoMSQL = xTenpoMSQL & " AND FCｻﾞｰ企業CD=" & aplngKigyoCd
			end if
		Case "GGR243"  'SVR
			xTenpoMSQL = " SELECT M_店舗.店舗CD FROM M_店舗 "
			xTenpoMSQL = xTenpoMSQL & " INNER JOIN"
			xTenpoMSQL = xTenpoMSQL & "       M_SVR担当店舗"
			xTenpoMSQL = xTenpoMSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xTenpoMSQL = xTenpoMSQL & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd
			xTenpoMSQL = xTenpoMSQL & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonId") & "'"
			xTenpoMSQL = xTenpoMSQL & "   AND M_SVR担当店舗.企業CD = " & apselKigyoCd
		end select	
	
	else
		if agstrProcId <> "GGR240" then
			'店舗選択ありの場合
			xTenpoCd=split(request("selTenpo"), ",")
		
			xFlg = 0
			For xIdx = 0 To Ubound(xTenpoCd)
				if CStr(left(xTenpoCd(xIdx),8)) = CStr(apselKigyoCd) then
					If xFlg = 0 then
						xTenpoMSQL = right(xTenpoCd(xIdx),4)
						xFlg = 1
					Else
						xTenpoMSQL = xTenpoMSQL  & "," & right(xTenpoCd(xIdx),4)
					End If
				end if
			Next
		end if	
	end if	
	
	'今回棚卸日を取得
	xSql = " SELECT 年月日 FROM G_棚卸F" 
	xSql = xSql & " WHERE 企業CD=" & apselKigyoCd
	if apstrTenpoCd <> "NOSELECT" then
		xSql = xSql	& " AND 店舗CD=" & apstrTenpoCd
	else
		if CStr(apselKigyoCd) <> CStr(aplngKigyoCd) and agstrProcId <> "GGR240" then
			xSql = xSql & " AND G_棚卸F.店舗CD IN (" & xTenpoMSQL & ")"
		end if
	end if
	xSql = xSql & " AND 年月日>='" & Format(DateAdd("d",-1,apstrDateFrom),"yyyy/mm/dd") & "'"
	xSql = xSql & " AND 年月日<='" & apstrDateTo & "'"
	xSql = xSql & " GROUP BY 年月日"
	xSql = xSql & " ORDER BY 年月日 DESC"

	xResult = cfMkArraySearchData(xSql,xTemp,xTmpData,false)		
	select case xResult
	case SQL_SUCCESS
		'最終棚卸日
		apstrLastTanaDate = xTmpData(0,0)					
		'前回棚卸日
		apstrZenTanaDate = Format(DateAdd("d",-1,apstrDateFrom),"yyyy/mm/dd")
	case SQL_NG
	'データ無し、エラー処理
		call csOutputLogTxt(Err.Number,"afGetTanaDate(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		call asErrorHTML(xResult)
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afGetTanaDate = xResult 

end function
%>


<%
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・ELSE･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case pError
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	case else
		xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg%><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
