<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応(gar380より流用) by 後藤
'************************************************************************

	'変数宣言
	'ログイン情報
	Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	Dim apstrReloadKigyoCd		'再読込み時選択企業CD
	Dim apblnFlgReload			'再読込フラグ
	'企業セレクト用変数
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	'地区セレクト用変数
	Dim aparrAreaDataTbl()
	Dim apintAreaDataCnt
	'業態セレクト用変数
	Dim aparrGyotaiDataTbl()
	Dim apintGyotaiDataCnt
	'店舗セレクト用変数
	Dim aparrTenpoDataTbl()
	Dim apintTenpoDataCnt
	'時間帯セレクト用変数
	Dim aparrTimeDataTbl()
	Dim apintTimeDataCnt
	'マスタ情報
	Dim agintBunseki			'分析時間
	Dim agstrMinTime			'営業開始時間
	Dim agstrMaxTime			'営業終了時間
	Dim agstrPrevTime			'出力時間区分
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

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--

// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin;

// ｳｲﾝﾄﾞｳを閉じる
function ajWindowChk()
{
	if (subWin==null){return true;}
	if (subWin.closed){return true;}
	
	subWin.close();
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
	'親子セレクトボックス
	Call csChgSecondListValue
	'店舗検索ｳｨﾝﾄﾞｳ
	Call csOpenTenpoSubWinS_multiChk
	
	'主処理
	Call asMain()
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
'*          　: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応 by 後藤
'************************************************************************
	
	apFcOwnerKigyoCd   = Session("wk_ComCD")	'企業CD
	agstrSysDate       = format(now,"yyyy/mm/dd")	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrReloadKigyoCd = Trim(CStr(Request("selKigyoList")))
	apblnFlgReload     = (apstrReloadKigyoCd <> "")
	If Not apblnFlgReload Then
		apstrReloadKigyoCd = "0"
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetDate() Then
		Exit Sub
	End If

	'検索条件の店舗ﾃﾞｰﾀ取得
	If Not afGetMst() Then
		Exit Sub
	End If
	
	'FC企業ﾏｽﾀの取得
	If Not afGetKigyoM() Then
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	Call asMakeMonth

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
'*  		　: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応 by 後藤
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xData()
	
	afGetDate = false
	
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業" & _
	       " LEFT JOIN M_企業修正 " & _
	       " ON M_企業.企業CD = M_企業修正.企業CD " & _
		   " WHERE M_企業.企業CD=" & apFcOwnerKigyoCd
	Select Case cfMkArraySearchData(xSql,xTemp,xData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetDate(kensaku.asp):" & err.Description, "Error", "gar381")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	end select
		
	'決算日を求める
	agintKessanD = right("00" & xData(1,0),2)	'決算日
	agintKessanM = right("00" & xData(0,0),2)	'決算月
	agintNendoFlg = xData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = xData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agintKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agintKessanM,agintKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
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
'*  		　: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応 by 後藤
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xTmepAry()
	Dim xIdx
	Dim xTo

	afGetMst = false
	
	'----------------------------------------------
	'売上基本マスタ取得	
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT "
	For xIdx = 0 To 47
		xSql = xSql & "出力順" & xIdx & ","
	Next
	xSql = xSql & "分析時間単位,出力時間区分"
	xSql = xSql & " FROM M_売上基本 "
	If apstrReloadKigyoCd = "0" Then
		xSql = xSql & " WHERE M_売上基本.企業CD = " & apFcOwnerKigyoCd
	Else
		xSql = xSql & " WHERE M_売上基本.企業CD = " & apstrReloadKigyoCd
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTmepAry, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar381")
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			agintBunseki = 1
			agstrPrevTime = 0
			agstrMinTime = "00:00"
			agstrMaxTime = "23:30"
			
		Case Else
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
		
	End Select
	
	'----------------------------------------------
	'時間帯ﾏｽﾀからﾃﾞｰﾀ取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 出力順,時間帯名称"
	xSql = xSql & " FROM M_時間帯"
	If apstrReloadKigyoCd = "0" Then
		xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd
	Else
		xSql = xSql & " WHERE 企業CD = " & apstrReloadKigyoCd
	End If
	xSql = xSql & " ORDER BY 出力順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintTimeDataCnt, aparrTimeDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar381")
			Call asErrorHTML(SQL_NG)
			Exit Function
	End Select
	
	
	'----------------------------------------------
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'----------------------------------------------
	'閉店の基点日
	Call csGetGetudoDate(agstrDefGetudo,agintKessanD,agintGetudoFlg,apstrKitenbi,xTo)

	'店舗配列取得(FCｼﾞｰ用)
	Select Case cfGetTenpoR(apFcOwnerKigyoCd, apstrKitenbi, 0, xTemp, xTmepAry, True)
		case SQL_NG
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar381")
			call asErrorHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE
			call asErrorHTML(2)
			exit function
	end select
	
	'表示対象の店舗のみ抽出
	apintTenpoDataCnt = 0
	Erase aparrTenpoDataTbl
	For xIdx = 0 To xTemp - 1
		If Trim(CStr(xTmepAry(0, xIdx))) = apstrReloadKigyoCd Then
			Redim Preserve aparrTenpoDataTbl(1, apintTenpoDataCnt)
			aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(xTmepAry(1, xIdx)))
			aparrTenpoDataTbl(1, apintTenpoDataCnt) = Trim(CStr(xTmepAry(2, xIdx)))
			apintTenpoDataCnt = apintTenpoDataCnt + 1
		End If
	Next
	
	
	'----------------------------------------------
	'業態ﾏｽﾀからﾃﾞｰﾀ取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT RIGHT('0000000' + CONVERT(VARCHAR, M_業態.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)"
	xSql = xSql & "     , 業態名称"
	xSql = xSql & "  FROM M_業態"
	If apstrReloadKigyoCd = "0" Then
		xSql = xSql & " WHERE 企業CD IN (SELECT DISTINCT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd & ")"
	Else
		xSql = xSql & " WHERE 企業CD = " & apstrReloadKigyoCd
	End If
	xSql = xSql & " ORDER BY 1,2"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintGyotaiDataCnt, aparrGyotaiDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar381")
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			If apstrReloadKigyoCd = "0" Then
				Call asErrorHTML(3)
				Exit Function
			End If
	End Select

	'----------------------------------------------
	'地区ﾏｽﾀからﾃﾞｰﾀ取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)"
	xSql = xSql & "     , 地区名称"
	xSql = xSql & "  FROM M_地区"
	If apstrReloadKigyoCd = "0" Then
		xSql = xSql & " WHERE 企業CD IN (SELECT DISTINCT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd & ")"
	Else
		xSql = xSql & " WHERE 企業CD = " & apstrReloadKigyoCd
	End If
	xSql = xSql & " ORDER BY 1,2"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintAreaDataCnt, aparrAreaDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", "gar381")
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			If apstrReloadKigyoCd = "0" Then
				Call asErrorHTML(4)
				Exit Function
			End If
	End Select
	
	afGetMst = True

End Function
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2010/03/16 Ver 10.3.16 FCｼﾞｰ対応(ｻﾞｰ企業取得)(共通関数化)  by 後藤
'************************************************************************
Dim xIdx 
	
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	Select Case cfGetKigyoR(apFcOwnerKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description, "Error","gar381")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
			
	End Select
	
	afGetKigyoM = true

end function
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
'*  		　: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応 by 後藤
'************************************************************************
	Dim xIdx
	Dim xintDefSort
	Dim xintDefPrevTani
	Dim xintDefJyoken
	Dim xintDefTenpoTani
	Dim xintDefJikanTani
	Dim xintDefDispDev
	
	If apblnFlgReload Then
		xintDefSort      = CInt(Trim(CStr(Request("rdoSort"))))
		xintDefPrevTani  = CInt(Trim(CStr(Request("rdoPrevTani"))))
		xintDefJyoken    = CInt(Trim(CStr(Request("rdoJyoken"))))
		xintDefTenpoTani = CInt(Trim(CStr(Request("rdoTenpoTani")))) - 1
		xintDefJikanTani = CInt(Trim(CStr(Request("rdoJikanTani"))))
		xintDefDispDev   = CInt(Trim(CStr(Request("hidReloadDispDev"))))
	Else
		xintDefSort      = 1
		xintDefPrevTani  = 1
		xintDefJyoken    = 3
		xintDefTenpoTani = 0
		xintDefJikanTani = 1
		xintDefDispDev   = 0
	End If
	
%>
<body onload="afInnerHTML(<%= xintDefJyoken%>);sfList(<%= xintDefTenpoTani%>);afChgTime(<%= xintDefJikanTani%>);" onunload="ajWindowChk();afjWinClose();">
<form action="../gar30/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
<table align="center" width="100%" height="100%">
<tr align="center">
	<td align="center">
		<table ALIGN="center" WIDTH="590px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="11%"  bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">出力順</font>
			</td>
			<td WIDTH="36%" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoSort" <%If xintDefSort = 1 Then Response.Write("checked") End If%>>金額順
				<input type="radio" value="2" name="rdoSort" <%If xintDefSort = 2 Then Response.Write("checked") End If%>>数量順
				<input type="radio" value="3" name="rdoSort" <%If xintDefSort = 3 Then Response.Write("checked") End If%>>粗利順
			</td>
			<td WIDTH="11%" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">ランク選択</font>
			</td>
			<td WIDTH="23%" bgcolor="<% = SELL_TABLE_FIELD %>">
				<select size="1" name="selRankList" style="WIDTH:70px">
					<option value="NOSELECT" selected>選択なし</option>
					<option value="A">A</option>
					<option value="B">B</option>
					<option value="C">C</option>
				</select>
			</td>
			<td WIDTH="19%" bgcolor="<% = SELL_TABLE_FIELD %>" align="right">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" onclick="reset();afInnerHTML(3);sfList(0);afChgTime(1);">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">検索条件</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);" <%If xintDefJyoken = 1 Then Response.Write("checked") End If%>>年度
				<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);" <%If xintDefJyoken = 2 Then Response.Write("checked") End If%>>月度
				<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);" <%If xintDefJyoken = 3 Then Response.Write("checked") End If%>>日
			</td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
				<font color="white">対象期間</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2"  rowspan="2" id="idTaisyo">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
				<font color="white">出力ﾊﾟﾀｰﾝ</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoPrevTani" <%If xintDefPrevTani = 1 Then Response.Write("checked") End If%>>メニュー別
				<input type="radio" value="2" name="rdoPrevTani" <%If xintDefPrevTani = 2 Then Response.Write("checked") End If%>>部門別
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoJikanTani" onclick='afChgTime(1)'>時間帯別
				<input type="radio" value="2" name="rdoJikanTani" onclick='afChgTime(2)'>時間別
			</td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white" id='idTimeNm'>時間指定</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" id='idTimeSel'>
				<div id="divTime1" style="display:none;">
					<select name="selTime" style="width:100%">
						<%Call csMakeList(aparrTimeDataTbl, 0, 1, Null, True, apintTimeDataCnt)%>
					</select>
				</div>
				<div id="divTime2" style="display:block;">
					<select name="selFHour" style="width:40px">
						<%For xIdx = CInt(Left(agstrMinTime, 2)) To CInt(Left(agstrMaxTime, 2))%>
						<option value="<%= Right("00" & xIdx, 2)%>"><%= Right("00" & (xIdx Mod 24), 2)%></option>
						<%Next%>
					</select>：
					<select name="selFMin" style="width:40px">
						<option value='00' selected>00</option>
						<%If CInt(agintBunseki) = 1 Then%>
						<option value='30'>30</option>
						<%End If%>
					</select>～
					<select name="selTHour" style="width:40px">
						<%For xIdx = CInt(Left(agstrMinTime, 2)) To CInt(Left(agstrMaxTime, 2))%>
						<option value="<%= Right("00" & xIdx, 2)%>"><%= Right("00" & (xIdx Mod 24), 2)%></option>
						<%Next%>
					</select>：
					<select name="selTMin" style="width:40px">
						<option value='00' selected>00</option>
						<%If CInt(agintBunseki) = 1 Then%>
						<option value='30'>30</option>
						<%End If%>
					</select>
				</div>
			</td>
		</tr>
		</table>
		<%If xintDefDispDev = 0 Then%>
		<div id="divArea" style="display:block;">
		<%Else%>
		<div id="divArea" style="display:none;">
		<%End If%>
			<table ALIGN="center" WIDTH="590px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="26px">
				<td WIDTH="11%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
					<font color="white">出力区分</font>
				</td>
				<td WIDTH="36%" height="25px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2">
					<input type="radio" value="1" name="rdoTempArea" onclick="sfList(0)" <%If xintDefTenpoTani = 0 Then Response.Write("checked") End If%>>地区別
					<input type="radio" value="2" name="rdoTempArea" onclick="sfList(1)">業態別<br>
					<input type="radio" value="3" name="rdoTempArea" onclick="sfList(2)">店舗別
					<input type="radio" value="4" name="rdoTempArea" onclick="sfList(3)" <%If xintDefTenpoTani = 3 Then Response.Write("checked") End If%>>総合計</td>
				</td>
				<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>'>
					<font color='white'>地区名称</font>
				</td>
				<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>
					<select name='selAreaCD' style='width:100%' onchange="frmKensaku.selCD.value = this.value;">
						<%Call csMakeList(aparrAreaDataTbl, 0, 1, Null, True, apintAreaDataCnt)%>
					</select>
				</td>
			</tr>
			<tr height='26px'>
				<td bgcolor='<% = SELL_TABLE_TITLE %>'>
					<font color='white'>帳票選択</font>
				</td>
				<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2' nowrap>
					<input type='radio' value='1' name='rdoList' checked>店舗明細
					<input type='radio' value='2' name='rdoList'>合計のみ
				</td>
			<tr>
			</table>
		</div>
		<%If xintDefDispDev = 1 Then%>
		<div id="divGyotai" style="display:block;">
		<%Else%>
		<div id="divGyotai" style="display:none;">
		<%End If%>
			<table ALIGN="center" WIDTH="590px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="26px">
				<td WIDTH="11%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
					<font color="white">出力区分</font>
				</td>
				<td WIDTH="36%" height="25px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2">
					<input type="radio" value="1" name="rdoTempGyotai" onclick="sfList(0)">地区別
					<input type="radio" value="2" name="rdoTempGyotai" onclick="sfList(1)" <%If xintDefTenpoTani = 1 Then Response.Write("checked") End If%>>業態別<br>
					<input type="radio" value="3" name="rdoTempGyotai" onclick="sfList(2)">店舗別
					<input type="radio" value="4" name="rdoTempGyotai" onclick="sfList(3)" <%If xintDefTenpoTani = 3 Then Response.Write("checked") End If%>>総合計</td>
				</td>
				<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>'>
					<font color='white'>業態名称</font>
				</td>
				<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>
					<select name='selGyotaiCD' style='width:100%' onchange="frmKensaku.selCD.value = this.value;">
						<%Call csMakeList(aparrGyotaiDataTbl, 0, 1, Null, True, apintGyotaiDataCnt)%>
					</select>
				</td>
			</tr>
			<tr height='26px'>
				<td bgcolor='<% = SELL_TABLE_TITLE %>'>
					<font color='white'>帳票選択</font>
				</td>
				<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2' nowrap>
					<input type='radio' value='1' name='rdoList' checked>店舗明細
					<input type='radio' value='2' name='rdoList'>合計のみ
				</td>
			<tr>
			</table>
		</div>
		<%If xintDefDispDev = 2 Then%>
		<div id="divTenpo" style="display:block;">
		<%Else%>
		<div id="divTenpo" style="display:none;">
		<%End If%>
			<table ALIGN="center" WIDTH="590px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="26px">
				<td WIDTH="11%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
					<font color="white">出力区分</font>
				</td>
				<td WIDTH="36%" height="25px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2">
					<input type="radio" value="1" name="rdoTempTenpo" onclick="sfList(0)">地区別
					<input type="radio" value="2" name="rdoTempTenpo" onclick="sfList(1)">業態別<br>
					<input type="radio" value="3" name="rdoTempTenpo" onclick="sfList(2)" <%If xintDefTenpoTani = 2 Then Response.Write("checked") End If%>>店舗別
					<input type="radio" value="4" name="rdoTempTenpo" onclick="sfList(3)" <%If xintDefTenpoTani = 3 Then Response.Write("checked") End If%>>総合計</td>
				</td>
				<td WIDTH='11%' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>
					<font color='white'>店舗名</font>
				</td>
				<td WIDTH='42%' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2' colspan='2'>
					<table BORDER='0' CELLSPACING='0' CELLPADDING='1'>
					<tr>
						<td>
							<select name='selTenpo' style='WIDTH: 160px' multiple size='3'>
								<%Call csMakeList(aparrTenpoDataTbl, 0, 1, Null, True, apintTenpoDataCnt)%>
							</select>
						</td>
						<td nowrap>
							<input align='center' type='button' width='100px' name='btnTenpo' value='店舗検索' onclick="afjWinClose();asOpenTenpoSubWinS_multiChk();">
						</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</div>
		<table ALIGN="left" WIDTH="277px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td WIDTH="23.4%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
				<font color="white">企業名(R)</font>
			</td>
			<td height="25px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" onchange="afjWinClose();afChgKigyo();">
					<%Call csMakeList(aparrKigyoDataTbl, 0, 1, apstrReloadKigyoCd, False, apintKigyoDataCnt)%>
				</select>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<input type="hidden" name="hidSysYear"       value="<%= DatePart("yyyy",now)%>">
<input type="hidden" name="hidSysMonth"      value="<%= DatePart("m",now)%>">
<input type="hidden" name="hidSysDay"        value="<%= DatePart("d",now)%>">
<input type="hidden" name="hidTenpoKbn"      value="1">
<input type="hidden" name="hidSentakuKbn"    value="1">
<input type="hidden" name="hidGatudo"        value="<%= agstrGetudo%>">
<input type="hidden" name="hidSTime"         value="<%= agstrMinTime%>">
<input type="hidden" name="hidETime"         value="<%= agstrMaxTime%>">
<input type="hidden" name="hidPrevTime"      value="<%= agstrPrevTime%>">
<input type="hidden" name="hidSelectKigyoCd" value="0" >
<input type="hidden" name="rdoTenpoTani"     value="<%= xintDefTenpoTani + 1%>">
<input type="hidden" name="selCD"            value="NOSELECT">
<input type="hidden" name="hidReloadDispDev" value="<%= xintDefDispDev%>">
</form>
</body>
</html>
<%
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
'*  		　: 2010/03/16 Rev 10.3.16 FCｼﾞｰ機能対応 by 後藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gar380/error.asp?errorCd=<% = pErrCd %>";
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


// 店舗セレクトボックスを選択なしのみ選択状態にする
function asTenpoNoselect(){
	var xIdx
	for (xIdx = 0; xIdx < frmKensaku.selTenpo.length; xIdx++) {
		frmKensaku.selTenpo[xIdx].selected = (xIdx == 0);
	}
}


// 出力区分変更時処理
function sfList(xFlg){
	
	afjWinClose();
	
	frmKensaku.rdoTenpoTani.value = parseInt(xFlg) + 1;
	frmKensaku.selCD.value = 'NOSELECT';
	
	// とりあえず全部有効化
	frmKensaku.selAreaCD.disabled   = false;
	frmKensaku.selGyotaiCD.disabled = false;
	frmKensaku.selTenpo.disabled    = false;
	frmKensaku.btnTenpo.disabled    = false;
	frmKensaku.rdoList[0].disabled  = false;
	frmKensaku.rdoList[1].disabled  = false;
	frmKensaku.rdoList[2].disabled  = false;
	frmKensaku.rdoList[3].disabled  = false;
	
	switch(xFlg){
	//地区選択時
	case 0:
		frmKensaku.rdoTempArea[0].checked = true;
		frmKensaku.rdoList[0].checked = true;
		frmKensaku.selAreaCD.selectedIndex = 0;
		frmKensaku.hidReloadDispDev.value = "0";
		document.getElementById("divArea").style.display = "block";
		document.getElementById("divGyotai").style.display = "none";
		document.getElementById("divTenpo").style.display = "none";
		break;
	//業態選択時
	case 1:
		frmKensaku.rdoTempGyotai[1].checked = true;
		frmKensaku.rdoList[2].checked = true;
		frmKensaku.selGyotaiCD.selectedIndex = 0;
		frmKensaku.hidReloadDispDev.value = "1";
		document.getElementById("divArea").style.display = "none";
		document.getElementById("divGyotai").style.display = "block";
		document.getElementById("divTenpo").style.display = "none";
		break;
	//店舗選択時
	case 2:
		frmKensaku.rdoTempTenpo[2].checked = true;
		asTenpoNoselect();
		frmKensaku.hidReloadDispDev.value = "2";
		document.getElementById("divArea").style.display = "none";
		document.getElementById("divGyotai").style.display = "none";
		document.getElementById("divTenpo").style.display = "block";
		break;
	//総合計選択時
	case 3:
		
		
		if (document.getElementById("divArea").style.display == "block") {
			//地区選択不可
			frmKensaku.selAreaCD.selectedIndex = 0;
			frmKensaku.selAreaCD.disabled = true;
			frmKensaku.rdoList[0].disabled =true;
			frmKensaku.rdoList[1].disabled =true;
		} else if (document.getElementById("divGyotai").style.display == "block") {
			//業態選択不可
			frmKensaku.selGyotaiCD.selectedIndex = 0;
			frmKensaku.selGyotaiCD.disabled = true;
			frmKensaku.rdoList[2].disabled =true;
			frmKensaku.rdoList[3].disabled =true;
		} else if (document.getElementById("divTenpo").style.display == "block") {
			//店舗選択不可
			frmKensaku.selTenpo.value ="NOSELECT";
			frmKensaku.selTenpo.disabled = true;
			frmKensaku.btnTenpo.disabled = true;
		}
		
		break;
	}
	
	return;

}


//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	jKigyoCd=<%= apstrReloadKigyoCd%>
	if (jKigyoCd == '0') {
		jKigyoCd == '';
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', <%=apFcOwnerKigyoCd%>, '<%=apstrKitenbi%>', 0, 1, jKigyoCd, undefined, 12)
}

//企業変更時、再読込み
function afChgKigyo()
{
	frmKensaku.target="fraKensaku";
	frmKensaku.action="kensaku.asp";
	frmKensaku.submit();
}

// 出力ﾊﾟﾀｰﾝ(時間)変更時処理
function afChgTime(xPhase){
	frmKensaku.rdoJikanTani[parseInt(xPhase) - 1].checked = true;
	if (xPhase == 1) {
		document.getElementById("divTime1").style.display = "block";
		document.getElementById("divTime2").style.display = "none";
	} else {
		document.getElementById("divTime1").style.display = "none";
		document.getElementById("divTime2").style.display = "block";
	}
	return;
}
//-->
</script>
<%
end sub
%>

