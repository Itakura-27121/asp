 <%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2010/03/16 Rev 10.3.16 SVR機能対応(gar380より流用) by 後藤
'************************************************************************

'変数宣言
'ログイン情報
Dim aplngSvrKigyoCd			'SVR企業CD(ﾛｸﾞｵﾝ企業)
Dim apstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim aglngTenpoCd			'所属店舗ｺｰﾄﾞ
Dim agintKBN				'店舗区分
'マスタ情報
Dim agstrTenpoDataTbl()		'店舗用
Dim agstrTenpoData			'店舗用(ﾘｽﾄ内全ﾃﾞｰﾀ)
Dim agstrChiku()			'地区用
Dim agstrGyotai()			'業態用
Dim agintBunseki			'分析時間
Dim agstrMinTime			'営業開始時間
Dim agstrMaxTime			'営業終了時間
Dim agstrPrevTime			'出力時間区分
Dim agstrTime()				'時間帯用
Dim agstrTimeCnt			'時間帯件数
'日付情報
Dim agstrSysDate			'ｼｽﾃﾑ日付
Dim agstrDefDate			'初期表示日付
Dim agintKessanM			'決算月
Dim agintKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agstrNendo				'当年度
Dim agstrDefNendo			'初期表示年度
Dim agstrGetudo				'当月度
Dim agstrDefGetudo			'初期表示月度
Dim apstrKitenbi			'基点日

'その他
Dim agblnResultFlg			'結果ﾌﾗｸﾞ 
Dim agstrTenpoDataCnt		'店舗保存配列・件数
Dim apintFcKubun		    'FC区分
Dim apintLength		        '店舗ｺｰﾄﾞ長

Dim agintMeisaiCnt	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function ajWindowChk()
	{
	if (subWin==null){
		return true;}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();}
}	
	//店舗検索ウィンドウclose
	function afjWinClose()
	{
		if(window.subWin){
			window.subWin.close();
	}
}
//-->
</script>
</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'*          　: 2010/03/15 Rev 10.3.15 店舗区分の取得処理を分割、各種ﾃﾞｰﾀ取得処理順変更 by 後藤
'*          　: 2010/03/17 Rev 10.3.17 SVR機能対応 by 後藤
'************************************************************************
	
	aplngSvrKigyoCd = Session("wk_ComCD")
	apstrSvrUserId = Session("LogonId")
'	aglngKigyoCd = Session("wk_ComCD")	'企業CD
	aglngTenpoCd = Session("wk_BrcCD")	'店舗CD
	apintFcKubun = 3	'SVR
	apintLength  = 12
	
	agstrSysDate = format(now,"yyyy/mm/dd")	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)

	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetDate=false) then
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetMst=false) then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	call asMakeMonth
End Sub
%>

<%
function afGetDate()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'*          　: 2010/03/17 Rev 10.3.17 SVR機能対応 by 後藤
'************************************************************************
Dim xSql				'SQL文字列
Dim xTemp				'xTemp
Dim xData()				'決算ﾃﾞｰﾀ
Dim xCol
	
	afGetDate = false
	
	'決算月・決算日を抽出
'	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付 FROM M_企業" & _
'	       " LEFT JOIN M_企業修正 " & _
'	       " ON M_企業.企業CD = M_企業修正.企業CD " & _
'		   " WHERE M_企業.企業CD=" & aglngKigyoCd
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業" & _
	       " LEFT JOIN M_企業修正 " & _
	       " ON M_企業.企業CD = M_企業修正.企業CD " & _
		   " WHERE M_企業.企業CD=" & aplngSvrKigyoCd
	Select Case cfMkArraySearchData(xSql,xTemp,xData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetDate(kensaku.asp):" & err.Description, "Error", "gar383")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	end select
		
	'店舗区分：本部
	agintKBN = 1
	'決算日を求める
	agintKessanD = right("00" & xData(1,0),2)	'決算日
	agintKessanM = right("00" & xData(0,0),2)	'決算月
	agintNendoFlg = xData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = xData(3,0)					'月度ﾌﾗｸﾞ

	
	'月度を検索
	call csGetGetudo(agstrSysDate,agintKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agintKessanM,agintKessanD,agintNendoFlg,agintGetudoFlg)
	
'	'初期表示日付を算出
'	if agintKbn = "1" then
'		xCol = 4
'	else
'		xCol = 5
'	end if
'	if not isNull(xData(xCol,0)) and xData(xCol,0) <> "" then
'		agstrDefDate = DateAdd("d",-1*cint(xData(xCol,0)),agstrSysDate)
'	else
'		agstrDefDate = agstrSysDate
'	end if
	'売上初期日付
	if not isNull(xData(4,0)) and xData(4,0) <> "" then
		agstrDefDate = DateAdd("d",-1*cint(xData(4,0)),agstrSysDate)
	else
		agstrDefDate = agstrSysDate
	end if
	
	'初期表示月度を検索
	call csGetGetudo(agstrDefDate,agintKessanD,agintGetudoFlg,agstrDefGetudo)
	'初期表示年度を検索
	agstrDefNendo = cfGetTaisyoNendo(agstrDefGetudo,agintKessanM,agintKessanD,agintNendoFlg,agintGetudoFlg)
	
	afGetDate = true

End function
%>

<%
function afGetMst()
'************************************************************************
'*  関数名　　: function afGetMst() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'*			  : 2010/03/15 Rev 10.3.15 閉店店舗対応 by 後藤
'*			  : 2010/03/17 Rev 10.3.17 SVR機能対応 by 後藤
'************************************************************************
Dim xSql			'SQL文
Dim xTemp			'Temp
Dim xTmepAry()		'Temp
Dim xIdx            'ｲﾝﾃﾞｯｸｽ
Dim xTo
Dim xDataIdx

	afGetMst = false
	
'	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	xSql = "SELECT 店舗区分 FROM M_店舗 WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
'	Select Case cfGetSearchData(xSql,agintKBN,true)
'	case SQL_NG
'	'ｴﾗｰ
'		Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar380")
'		call asErrorHTML(SQL_NG)
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		call asErrorHTML(2)
'		exit function
'	end select

	'----------------------------------------------
	'売上基本マスタ取得	
	'----------------------------------------------
	xSql = "SELECT " & _
		   " 出力順0,出力順1,出力順2,出力順3,出力順4,出力順5,出力順6,出力順7,出力順8,出力順9,出力順10,出力順11" & _
		   ",出力順12,出力順13,出力順14,出力順15,出力順16,出力順17,出力順18,出力順19,出力順20,出力順21,出力順22,出力順23" & _
		   ",出力順24,出力順25,出力順26,出力順27,出力順28,出力順29,出力順30,出力順31,出力順32,出力順33,出力順34,出力順35" & _
		   ",出力順36,出力順37,出力順38,出力順39,出力順40,出力順41,出力順42,出力順43,出力順44,出力順45,出力順46,出力順47" & _
	       ",分析時間単位,出力時間区分" & _
	       " FROM M_売上基本 " & _
	       " WHERE M_売上基本.企業CD = " & aplngSvrKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTmepAry,True)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar383")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(6)
		exit function
	case else
		agintBunseki = cint(xTmepAry(48,0))
		agstrPrevTime = cint(xTmepAry(49,0))
		xTemp = 0
		for xIdx = 0 to 47
			if cint(xTmepAry(xIdx,0))=1 then
				agstrMinTime = cfZeroFmt(int(xIdx/2),2) & ":" & cfZeroFmt((xIdx/2-int(xIdx/2))*60,2) 
			end if
			if cint(xTmepAry(xIdx,0))>cint(agstrMaxTime) then
				agstrMaxTime = xTmepAry(xIdx,0)
				xTemp = xIdx
			end if
		next
		if agintBunseki = 1 then
		'時分単位
			xTemp = xTemp + 1
		else
		'時間単位
			xTemp = xTemp + 2
		end if
		agstrMaxTime = cfZeroFmt(int(xTemp/2),2) & ":" & cfZeroFmt((xTemp/2-int(xTemp/2))*60,2)
		if agstrMinTime >= agstrMaxTime then
			agstrMaxTime = cfZeroFmt(cint(left(agstrMaxTime,2))+24,2) & right(agstrMaxTime,3)
		end if
		
	end select
	
	'----------------------------------------------
	'時間帯ﾏｽﾀからﾃﾞｰﾀ取得
	'----------------------------------------------
	xSql = " SELECT 出力順,時間帯名称 " & _
		   " FROM M_時間帯" & _
		   " WHERE 企業CD=" & aplngSvrKigyoCd & _
	       " ORDER BY 出力順" 
	select case cfMkArraySearchData(xSql,agstrTimeCnt,agstrTime,True)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar383")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(5)
		exit function
	end select
	
	if agintKBN = "1" then
	'本部の場合のみ

		'----------------------------------------------
		'店舗ﾏｽﾀからﾃﾞｰﾀ取得
		'----------------------------------------------
'		xSql = " SELECT 店舗CD,店舗名称,業態CD" & _
'			   " FROM M_店舗" & _
'			   " WHERE 企業CD=" & aglngKigyoCd & _
'			   " AND 店舗区分=0" & _
'		       " ORDER BY 店舗CD" 
'		select case cfMkArraySearchData(xSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)

		'閉店の基点日
		Call csGetGetudoDate(agstrDefGetudo,agintKessanD,agintGetudoFlg,apstrKitenbi,xTo)

		'店舗配列取得(SVR用)
'		Select Case cfGetTenpo(aglngKigyoCd, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Select Case cfGetTenpoSVR(aplngSvrKigyoCd, apstrSvrUserId, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar383")
			call asErrorHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			call asErrorHTML(2)
			exit function
		end select

		'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
		agstrTenpoData = ""
		For xDataIdx = 0 To agstrTenpoDataCnt-1
			If agstrTenpoData <> "" Then
				agstrTenpoData = agstrTenpoData + ","
			End If
			agstrTenpoData = agstrTenpoData & agstrTenpoDataTbl(0,xDataIdx)
		Next

		'----------------------------------------------
		'業態ﾏｽﾀからﾃﾞｰﾀ取得
		'----------------------------------------------
'		xSql = " SELECT 業態CD,業態名称" & _
		xSql = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4) as 企業業態CD,業態名称"
		xSql = xSql & " FROM M_業態 INNER JOIN M_店舗 ON M_業態.企業CD = M_店舗.企業CD AND M_業態.業態CD = M_店舗.業態CD"
		xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_SVR担当店舗 "
		xSql = xSql & "              WHERE ﾛｸﾞｲﾝ企業CD = " & aplngSvrKigyoCd
		xSql = xSql & "                AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & apstrSvrUserId & "') AS M_SVR担当店舗"
		xSql = xSql & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " GROUP BY M_業態.業態CD, M_業態.業態名称,M_業態.企業CD"
		xSql = xSql & " ORDER BY 企業業態CD"
		select case cfMkArraySearchData(xSql,xTemp,agstrGyotai,True)
		case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar383")
			call asErrorHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			call asErrorHTML(3)
			exit function
		end select

		'----------------------------------------------
		'地区ﾏｽﾀからﾃﾞｰﾀ取得
		'----------------------------------------------
'		xSql = " SELECT 地区CD,地区名称 " & _
		xSql = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4) AS 企業地区CD,地区名称"
		xSql = xSql & " FROM M_地区 INNER JOIN M_店舗 ON M_地区.企業CD = M_店舗.企業CD AND M_地区.地区CD = M_店舗.地区CD"
		xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_SVR担当店舗 "
		xSql = xSql & "              WHERE ﾛｸﾞｲﾝ企業CD = " & aplngSvrKigyoCd
		xSql = xSql & "                AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & apstrSvrUserId & "') AS M_SVR担当店舗"
		xSql = xSql & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " GROUP BY M_地区.地区CD, M_地区.地区名称,M_地区.企業CD"
		xSql = xSql & " ORDER BY 企業地区CD"
		select case cfMkArraySearchData(xSql,xTemp,agstrChiku,True)
		case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar383")
			call asErrorHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			call asErrorHTML(4)
			exit function
		end select
			
	end if
	
	afGetMst = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'*			  : 2010/03/15 Rev 10.3.15 店舗検索ｳｨﾝﾄﾞｳの追加　by 後藤
'************************************************************************
%>
	<!--HTML本文開始-->
<%	if agintKBN = "1" then	%>
	<body onload="afInnerHTML(3);sfList(0);afChgTime(1);" onunload="ajWindowChk();afjWinClose();">
<%	else%>
	<body onload="afInnerHTML(3);afChgTime(1);" onunload="ajWindowChk();">
<%	end if%>	
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align="center" width=100% height=100%>
	<tr align="center">
		<td align="center">
		<!--検索条件ヘッダ-->
		<table ALIGN="center" WIDTH="590px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="11%"  bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">出力順</font></td>
			<td WIDTH="36%" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoSort" checked>金額順
				<input type="radio" value="2" name="rdoSort">数量順
				<input type="radio" value="3" name="rdoSort">粗利順</td>
			<td WIDTH="11%" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">ランク選択</font></td>
			<td WIDTH="23%" bgcolor="<% = SELL_TABLE_FIELD %>">
				<select size="1" name="selRankList" style="WIDTH:70px">
					<option value="NOSELECT" selected>選択なし</option>
					<option value="A">A</option>
					<option value="B">B</option>
					<option value="C">C</option></select></td>
			<td WIDTH="19%" bgcolor="<% = SELL_TABLE_FIELD %>" align="right">
<%	if agintKBN = "1" then	%>
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHTML(3);sfList(0);afChgTime(1);"></td></tr>
<%	else%>
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHTML(3);afChgTime(1);"></td></tr>
<%	end if%>	
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">検索条件</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);" >年度
				<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);">月度
				<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);" checked>日</td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
				<font color="white">対象期間</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2"  rowspan="2" id="idTaisyo"></td></tr>
		 <tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
				<font color="white">出力ﾊﾟﾀｰﾝ</font>	</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoPrevTani" checked>メニュー別
				<input type="radio" value="2" name="rdoPrevTani">部門別</td>
		 <tr>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoJikanTani" onclick='afChgTime(1)' checked>時間帯別
				<input type="radio" value="2" name="rdoJikanTani" onclick='afChgTime(2)'>時間別</td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white" id='idTimeNm'>時間指定</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" id='idTimeSel'>
			</td></tr>
		</table>
<%
	if agintKBN = "1" then
%>
		<div id="divSentaku"></div>
<%
	else
%>			
		<input type="hidden" name="rdoTenpoTani" value="3">
		<input type="hidden" name="rdoList" value="1">
<%
	end if
%>
	</td></tr></table>
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
		<input type="hidden" name="hidSentakuKbn" value="1">
		<input type="hidden" name="hidGatudo" value="<% = agstrGetudo %>">
		<input type="hidden" name="hidSTime" value="<% = agstrMinTime %>">
		<input type="hidden" name="hidETime" value="<% = agstrMaxTime %>">
		<input type="hidden" name="hidPrevTime" value="<% = agstrPrevTime %>">
		<input type="hidden" name="selKigyoList" value="<% = aplngSvrKigyoCd %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
	</form>
	</body>
	</html>
<%

	call csOpenTenpoSubWinS_multiChk
End Sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/09 Ver 001 版数を001とする  by 山村
'*			  : 2010/03/10 Rev 10.3.10 店舗検索ｳｨﾝﾄﾞｳの追加　by 後藤
'*			  : 2010/03/17 Rev 10.3.17 SVR対応　by 後藤
'************************************************************************
Dim xIdx

on error resume next

%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var ajstrYear;
var ajstrMonth;
var ajstrDay;
var apOnchange;
	if (apFlg==3) {
		apOnchange="onchange='afGetYoubiFrom();afGetYoubiTo();'";
	}

	//対象期間FROM(年)
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnchange + ">";
	switch (apFlg) {
	case 1:
	<%	for xIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
		ajstrYear = ajstrYear + "<option value='<% = xIdx %>'><%=xIdx%></option>";
	<%	next %>
		break;
	case 2:
	<%	for xIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
		ajstrYear = ajstrYear + "<option value='<% = xIdx %>'><%=xIdx%></option>";
	<%	next %>
		break;
	default:
	<%	for xIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
		ajstrYear = ajstrYear + "<option value='<% = xIdx %>'><%=xIdx%></option>";
	<%	next %>
	}
	
	apstrHTML = apstrHTML + ajstrYear;
	
	if (apFlg!=1){
		//対象期間FROM(月)
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnchange + ">";
	<%	for xIdx = 1 to 12 %>
		ajstrMonth = ajstrMonth + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
	<%	next %>
		if (apFlg==3){
			apstrHTML = apstrHTML + ajstrMonth + "</select>&nbsp;月&nbsp;";
		}else{
			apstrHTML = apstrHTML + ajstrMonth + "</select>&nbsp;月度&nbsp;";
		}
	}else{
		apstrHTML = apstrHTML + "</select>&nbsp;年度&nbsp;";
	}

	if (apFlg==3){
		//対象期間FROM(日)
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnchange + ">";
	<% for xIdx = 1 to 31 %>
		ajstrDay = ajstrDay + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
	<% next %>
		apstrHTML = apstrHTML + ajstrDay + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
	}

	apstrHTML = apstrHTML + "&nbsp;～</br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnchange + ">";
	apstrHTML = apstrHTML + ajstrYear;

	if (apFlg!=1){
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnchange + ">";
		if (apFlg==3){
			apstrHTML = apstrHTML + ajstrMonth + "</select>&nbsp;月&nbsp;";
		}else{
			apstrHTML = apstrHTML + ajstrMonth + "</select>&nbsp;月度&nbsp;";
		}
	}else{
		apstrHTML = apstrHTML + "</select>&nbsp;年度&nbsp;";
	}

	if (apFlg==3){
		apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnchange + ">";
		apstrHTML = apstrHTML + ajstrDay + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
	}

	idTaisyo.innerHTML = apstrHTML;
	
	switch (apFlg) {
	case 1:
		frmKensaku.TaisyoFrom_Year.value=<% = agstrDefNendo %>;
		frmKensaku.TaisyoTo_Year.value=<% = agstrDefNendo %>;
		break;
	case 2:
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDate,4) %>;
		frmKensaku.TaisyoFrom_Month.value="<% = right(agstrDefGetudo,2) %>";
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDate,4) %>;
		frmKensaku.TaisyoTo_Month.value="<% = right(agstrDefGetudo,2) %>";
		break;
	default :
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDate,4) %>;
		frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrDefDate,6,2) %>";
		frmKensaku.TaisyoFrom_Day.value="<% = right(agstrDefDate,2) %>";
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDate,4) %>;
		frmKensaku.TaisyoTo_Month.value="<% = mid(agstrDefDate,6,2) %>";
		frmKensaku.TaisyoTo_Day.value="<% = right(agstrDefDate,2) %>";
		afGetYoubiFrom();
		afGetYoubiTo();
		}
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	
	if (document.frmKensaku.rdoJyoken[0].checked==true){
	//年
		
		//対象年(From,To)大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}
			
	//月	
	}else if (document.frmKensaku.rdoJyoken[1].checked==true){

		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		
		//システム日付以降はエラー
		if (frmKensaku.hidGatudo.value < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}

		
	//日	
	}else{

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
		
		//システム日付以降はエラー
		if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};

	}
		return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}
<%
	if agintKBN = "1" then
%>

function sfList(xFlg){

	afjWinClose();

var xHTML;
var xChohyo;
		
	xHTML = "<table ALIGN='center' WIDTH='590px' BORDER='1' CELLSPACING='1' CELLPADDING='1' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
	xHTML = xHTML + "<tr height='26px'>"
	xHTML = xHTML + "<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
	xHTML = xHTML + "<font color='white'>出力区分</font></td>"
	xHTML = xHTML + "<td WIDTH='36%' height='25px' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2'>"
	xHTML = xHTML + "<input type='radio' value='1' name='rdoTenpoTani' onclick='sfList(0)'>地区別 "
	xHTML = xHTML + "<input type='radio' value='2' name='rdoTenpoTani' onclick='sfList(1)'>業態別<br>"
	xHTML = xHTML + "<input type='radio' value='3' name='rdoTenpoTani' onclick='sfList(2)'>店舗別"
//	xHTML = xHTML + "<input type='radio' value='4' name='rdoTenpoTani' onclick='sfList(3)'>総合計</td>"

	switch(xFlg){
	//地区選択時
	case 0:		
		if(frmKensaku.hidSentakuKbn.value==2 || frmKensaku.hidSentakuKbn.value==5 || frmKensaku.hidSentakuKbn.value==6){
			if (frmKensaku.rdoList[0].checked == true){
				xChohyo = 1;
			}else{	
				xChohyo = 2;}			
		}else{
			xChohyo = 1;}

		xHTML = xHTML + "<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>地区名称</font></td>"
		xHTML = xHTML + "<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xHTML = xHTML + "<select name='selCD' style='width:100%'>"
		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
		<%for xIdx = 0 to ubound(agstrChiku,2)%>
			xHTML = xHTML + "<option value='<%=agstrChiku(0,xIdx)%>'><%=agstrChiku(1,xIdx)%></option>"
		<%next%>
		xHTML = xHTML + "</select></td></tr>"
		xHTML = xHTML + "<tr height='26px'>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>帳票選択</font></td>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>'  colspan='2' nowrap>"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoList' checked>店舗明細"
		xHTML = xHTML + "<input type='radio' value='2' name='rdoList'>合計のみ"
		xHTML = xHTML + "</td></tr></table>"
	
		divSentaku.innerHTML=xHTML;
		frmKensaku.hidSentakuKbn.value=xFlg+1;
		frmKensaku.rdoTenpoTani[0].checked = true;
		frmKensaku.rdoList[xChohyo-1].checked = true;
		return true;
	//業態選択時
	case 1:
		if(frmKensaku.hidSentakuKbn.value==1 || frmKensaku.hidSentakuKbn.value==5 || frmKensaku.hidSentakuKbn.value==6){
			if (frmKensaku.rdoList[0].checked == true){
				xChohyo = 1;
			}else{	
				xChohyo = 2;}			
		}else{
			xChohyo = 1;}

		xHTML = xHTML + "<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>業態名称</font></td>"
		xHTML = xHTML + "<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xHTML = xHTML + "<select name='selCD' style='width:100%'>"
		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
		<%for xIdx = 0 to ubound(agstrGyotai,2)%>
			xHTML = xHTML + "<option value='<%=agstrGyotai(0,xIdx)%>'><%=agstrGyotai(1,xIdx)%></option>"
		<%next%>
		xHTML = xHTML + "</select></td></tr>"
		xHTML = xHTML + "<tr height='26px'>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>帳票選択</font></td>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>'  colspan='2' nowrap>"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoList' checked>店舗明細"
		xHTML = xHTML + "<input type='radio' value='2' name='rdoList'>合計のみ</td></tr>"
		xHTML = xHTML + "</table>"
	
		divSentaku.innerHTML=xHTML;	
		frmKensaku.hidSentakuKbn.value=xFlg+1;
		frmKensaku.rdoTenpoTani[1].checked = true;
		frmKensaku.rdoList[xChohyo-1].checked = true;
		return true;
	//店舗選択時
	case 2:
	
		xHTML = xHTML + "<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
		xHTML = xHTML + "<font color='white'>店舗名</font></td>"
		xHTML = xHTML + "<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2' colspan='2'>"
//		xHTML = xHTML + "<select name='selTenpo' style='WIDTH: 155px' multiple size='3'>"
		xHTML = xHTML + "<table BORDER='0' CELLSPACING='0' CELLPADDING='1'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td>"
		xHTML = xHTML + "<select name='selTenpo' style='WIDTH: 160px' multiple size='3'>"
		xHTML = xHTML + "<option selected value='NOSELECT'>選択なし</option>"
		<%	for xIdx=0 to agstrTenpoDataCnt-1%>
		xHTML = xHTML + "<option value='<% = agstrTenpoDataTbl(0,xIdx)%>'><% = agstrTenpoDataTbl(1,xIdx) %></option>"
		<%	next%>
		xHTML = xHTML + "</select>"
//		xHTML = xHTML + "</td></tr></table>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td nowrap>"
		xHTML = xHTML + "<input align='center' type='button' width='100px' name='btnTenpo' value='店舗検索' onclick=\"afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngSvrKigyoCd%>,'<%=apstrKitenbi%>',0,<%=apintFcKubun%>,'',undefined,<%=apintLength%>);\">"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"

		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr></table>"
	
		divSentaku.innerHTML=xHTML;
		frmKensaku.hidSentakuKbn.value=xFlg+1;
		frmKensaku.rdoTenpoTani[2].checked = true;
		return true;
	//総合計選択時
	case 3:
		if(frmKensaku.hidSentakuKbn.value==3){
			//店舗選択不可
			frmKensaku.selTenpo.value ="NOSELECT";
			frmKensaku.selTenpo.disabled = true;
			frmKensaku.btnTenpo.disabled = true;
		}else if(frmKensaku.hidSentakuKbn.value<3){
			//帳票選択を押下不可に
			frmKensaku.selCD.value ="NOSELECT";
			frmKensaku.selCD.disabled = true;
			frmKensaku.rdoList[0].disabled =true;
			frmKensaku.rdoList[1].disabled =true;
		}
		frmKensaku.hidSentakuKbn.value= eval(frmKensaku.hidSentakuKbn.value) + xFlg + 1;
		
		return true;
	}
}
<%
	end if
%>

function afChgTime(xPhase){
var xHTML;
<%
Dim xHHTML
Dim xMHTML
Dim xTemp
	
	'HTML(時)
	for xIdx =cint(left(agstrMinTime,2)) to cint(left(agstrMaxTime,2))
		if xIdx >= 24 then
			xHHTML = xHHTML & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xIdx-24,2) & "</option>"
		else
			xHHTML = xHHTML & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xIdx,2) & "</option>"
		end if
	next
	'HTML(分)
	if cint(agintBunseki) = 1 then
	'時分単位
		xMHTML = "<option value='00' selected>00</option><option value='30'>30</option>"
	else
	'時間単位
		xMHTML = "<option value='00' selected>00</option>"
	end if
%>

	if (xPhase == 1){
		xHTML = "<select id=select1 name='selTime' style='width:100%'>";
		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
		<%for xIdx = 0 to ubound(agstrTime,2)%>
			xHTML = xHTML + "<option value='<%=agstrTime(0,xIdx)%>'><%=agstrTime(1,xIdx)%></option>"
		<%next%>	
		xHTML = xHTML + "</select>"}
	else{
		xHTML = "<select id=select1 name='selFHour' style='width:40px'>";
		xHTML = xHTML + "<%= xHHTML %>";
		xHTML = xHTML + "</select>：";
		xHTML = xHTML + "<select id=select1 name='selFMin' style='width:40px'>";
		xHTML = xHTML + "<%= xMHTML %>";
		xHTML = xHTML + "</select>～";
		xHTML = xHTML + "<select id=select1 name='selTHour' style='width:40px'>";
		xHTML = xHTML + "<%= xHHTML %>";
		xHTML = xHTML + "</select>：";
		xHTML = xHTML + "<select id=select1 name='selTMin' style='width:40px'>";
		xHTML = xHTML + "<%= xMHTML %>";
		xHTML = xHTML + "</select>";
	}
	idTimeSel.innerHTML = xHTML;
}
//-->
</script>
<%
end sub
%>

