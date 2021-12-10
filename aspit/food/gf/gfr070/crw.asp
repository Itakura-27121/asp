<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp" -->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2002/03/14 Ver 001 版数を001とする  by 林田
'*              : 2010/04/22 Rev 10.4.22 SVF化、FCE･FCR･SVR対応  by Tanaka
'*              : 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD

Dim agstrNengetu		'年月
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO

Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim agstrTenpoData
Dim agstrKigyoData

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim agintNoSelect		'店舗選択なし

Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分

Const KESSAN_NOSET = 2	'決算日取得ｴﾗｰ
Const WORK_SET_ERR = 3	'ﾜｰｸﾌｧｲﾙ作成ｴﾗｰ


	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim agstrSelTenpo
Dim xIdx
Dim xIdx2
Dim agstrComp
Dim xintNoSelect
Dim tempDateF
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	
'ループ用配列作成
	if Request("selTenpo") = "0" or Request("selTenpo") = "NOSELECT" then
'		agstrTenpoData	= Request("hidTenpoData")
		'店舗未選択時、閉店店舗も含める	
		If Not cfGetTenpoCSV(Request("hidKigyoCd"), Session("LogonId"), 0, Right(Session("PROCID"),1), agstrTenpoData, False, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit sub
		End If
		xintNoSelect = 1
	else
		agstrTenpoData	= Request("selTenpo")
		xintNoSelect = 0
	end if
	
	if agstrTenpoData = "" then
		exit sub
	end if
	
	Redim aparrKigyoLoopDataTbl(0)
	Redim aparrTenpoCSVLoopDataTbl(0)
	'通常
	if right(session("ProcId"),1) = "0" then
		aparrKigyoLoopDataTbl(0) = Request("hidKigyoCd")
		aparrTenpoCSVLoopDataTbl(0) = agstrTenpoData
	'FCｼﾞｰ、FCｻﾞｰ
	elseif (right(session("ProcId"),1) = "1" or right(session("ProcId"),1) = "2") then
		'企業選択時
		if request("selKigyo") <> "0" then
			aparrKigyoLoopDataTbl(0) = request("selKigyo")
			'店舗未選択時
			if Request("selTenpo") = "0" or Request("selTenpo") = "NOSELECT" then
				aparrTenpoCSVLoopDataTbl(0) = agstrTenpoData
			else
				xIdx = 0
				agstrSelTenpo = ""
				agstrTenpoData = replace(agstrTenpoData,", ",",")
				agstrComp = mid(agstrTenpoData,1,12)
				if right("0000000" & request("selKigyo"),8) = left(trim(agstrComp),8) then
					agstrSelTenpo = agstrComp
				end if
				xIdx = instr(agstrTenpoData,",")
			
				do while xIdx <> 0
					agstrComp = mid(agstrTenpoData,xIdx+1,12)
					if right("0000000" & request("selKigyo"),8) = left(trim(agstrComp),8) then
						if agstrSelTenpo = "" then
							agstrSelTenpo = agstrComp
						else
							agstrSelTenpo = agstrSelTenpo & "," & agstrComp
						end if
					end if
					xIdx = xIdx + 1
					xIdx = instr(xIdx,agstrTenpoData,",")
				loop
				aparrTenpoCSVLoopDataTbl(0) = agstrSelTenpo
			end if
				
		'企業未選択時
		else
			xIdx = 0
			xIdx2 = 0
			agstrSelTenpo = ""
			agstrTenpoData = replace(agstrTenpoData,", ",",")
			agstrComp = mid(agstrTenpoData,1,12)
			aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
			agstrSelTenpo = agstrComp
			xIdx = instr(agstrTenpoData,",")
		
			do while xIdx <> 0
				agstrComp = mid(agstrTenpoData,xIdx+1,12)
				if aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8) then
					if agstrSelTenpo = "" then
						agstrSelTenpo = agstrComp
					else
						agstrSelTenpo = agstrSelTenpo & "," & agstrComp
					end if
				else
					aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
					xIdx2 = xIdx2 + 1
					Redim Preserve aparrKigyoLoopDataTbl(xIdx2)
					Redim Preserve aparrTenpoCSVLoopDataTbl(xIdx2)
					aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
					agstrSelTenpo = agstrComp
				end if
				xIdx = xIdx + 1
				xIdx = instr(xIdx,agstrTenpoData,",")
			loop
			aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
		end if
	'SVR
	elseif right(session("ProcId"),1) = "3" then
		xIdx = 0
		xIdx2 = 0
		agstrSelTenpo = ""
		agstrTenpoData = replace(agstrTenpoData,", ",",")
		agstrComp = mid(agstrTenpoData,1,12)
		aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
		agstrSelTenpo = agstrComp
		xIdx = instr(agstrTenpoData,",")
	
		do while xIdx <> 0
			agstrComp = mid(agstrTenpoData,xIdx+1,12)
			if aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8) then
				if agstrSelTenpo = "" then
					agstrSelTenpo = agstrComp
				else
					agstrSelTenpo = agstrSelTenpo & "," & agstrComp
				end if
			else
				aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
				xIdx2 = xIdx2 + 1
				Redim Preserve aparrKigyoLoopDataTbl(xIdx2)
				Redim Preserve aparrTenpoCSVLoopDataTbl(xIdx2)
				aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
				agstrSelTenpo = agstrComp
			end if
			xIdx = xIdx + 1
			xIdx = instr(xIdx,agstrTenpoData,",")
			agstrComp = ""
		loop
		aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
		
	end if

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	agstrSysDate = cfSetDatetime()				'ｼｽﾃﾑ日付	
	agstrSessionID = Session.SessionID			'SESSIONID
	tempDateF = ""
	
	'DB接続
	call cfConnectDatabase

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrSysDate)
	End If

	'帳票ﾏｲﾅｽ表示区分を取得
	If afGetMinusDisplayKbn() = False Then Exit Sub

	For xIdx = 0 To ubound(aparrKigyoLoopDataTbl)
		agintKigyoCd = clng(aparrKigyoLoopDataTbl(xIdx))
		agstrTenpoData = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'締日取得
		if afGetShimebi() = false then exit sub
		
		'SVR 総合計出力チェック
		if xintNoSelect = 1 and right(session("ProcId"),1) = "3" then
			if right(session("ProcId"),1) = "3" and tempDateF <> "" then
				if tempDateF <> agstrDateF then
					xintNoSelect = 0
				end if
			else
				tempDateF = agstrDateF
			end if
			
			'SVR 総合計出力(科目)チェック
			if xIdx > 0 then
				select case afKamokuChk(aparrKigyoLoopDataTbl(xIdx),aparrKigyoLoopDataTbl(xIdx-1))
				case SQL_NG
					exit sub
				case SQL_DATA_NONE
					xintNoSelect = 0
				case SQL_SUCCESS
			
				end select
			end if
			'総合計は最後のみ
			if xIdx <> ubound(aparrKigyoLoopDataTbl) then
				agintNoSelect = 0
			else
				agintNoSelect = xintNoSelect
			end if
		else
			agintNoSelect = xintNoSelect
		end if

	
		'ｽﾄｱﾄﾞ実行・ﾜｰｸﾌｧｲﾙ作成
		if afGetData() = false then exit sub
		
	Next
	Call csSetPGSTATUS_Bar(10)
	if afUpdData() = false then exit sub
	Call csSetPGSTATUS_Bar(4)
	'ﾚﾎﾟｰﾄ表示
	call afOpenRpt	

end sub
%>

<%
Function afGetMinusDisplayKbn()
'************************************************************************
'*  関数名　　: Function afGetMinusDisplayKbn()
'*  版数　　　: 001
'*  機能概要　: 帳票ﾏｲﾅｽ表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴  : 2011/04/26 Rev 11.4.26 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetMinusDisplayKbn = False 

	xSql = ""
	xSql = xSql & " SELECT 帳票ﾏｲﾅｽ表示区分"
	xSql = xSql & " FROM M_損益基本"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(Err.Number, "afGetMinusDisplayKbn(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apstrMinusDispKbn = "0"
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り
			apstrMinusDispKbn = Cstr(xData(0,0))
	End Select

	afGetMinusDisplayKbn = True

End Function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: ｽﾄｱﾄﾞ実行・ﾜｰｸﾌｧｲﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
	afGetData = false


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'PF_損益計算書単月
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PF_SVF_損益計算書_12"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)									'戻り値
		.Parameters.Append .CreateParameter("varSessionID",200,1,20,trim(agstrSessionID))		'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("varSysDate",200,1,19,trim(agstrSysDate))			'作成日時
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,trim(agintKigyoCd))					'企業CD
		.Parameters.Append .CreateParameter("TenpoCd",200,1,4000,trim(replace(agstrTenpoData," ","")))					'店舗CD
		.Parameters.Append .CreateParameter("varNen",200,1,7,trim(agstrNengetu))				'累計年月TO
		.Parameters.Append .CreateParameter("varDateF",200,1,10,trim(agstrDateF))				'年月日FROM
		.Parameters.Append .CreateParameter("varDateT",200,1,10,trim(agstrDateT))				'年月日TO
		.Parameters.Append .CreateParameter("NoSelect",3,1,,trim(agintNoSelect))				'店舗選択なしﾌﾗｸﾞ
		.Parameters.Append .CreateParameter("FCKbn",3,1,,trim(right(session("ProcId"),1)))		'FC区分
		'実行
		.Execute

	End With
		
	'ｴﾗｰｺｰﾄﾞｾｯﾄ
	apintErr = apobjCommand.Parameters("Return_Value").value

'	if apintErr = 99 then				'ｴﾗｰ時
	if apintErr = 99 or (apintErr = "" or isnull(apintErr)=true) then				'ｴﾗｰ時
		Call csOutputLogTxt(err.number, "afGetData: " & Err.Description , "Error", Session("PROCID"))
		call asErrorHTML(WORK_SET_ERR)	
		exit function
'	elseif apintErr = -100 or (apintErr = "" or isnull(apintErr)=true) then			'ﾃﾞｰﾀ無し時 
	elseif apintErr = -100 then
		call asErrorHTML(SQL_DATA_NONE)
		exit function	
	end if

	afGetData = true
	
end function
%>	
<%
function afUpdData()
'************************************************************************
'*  関数名　　: function afUpdData()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾌｧｲﾙ更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/04/28 Ver 001 版数を001とする  by Tanaka
'************************************************************************
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim xSql
Dim xCnt
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM
Dim xNenFrom
Dim xGetsuFrom
Dim xIdx
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim xKigyoTenpo

	afUpdData = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase
	
	'実績のない閉店店舗データを削除する	
	xSql = ""	
	xSql = xSql & "DELETE FROM SVF_損益計算書_12 "
	xSql = xSql & " WHERE SVF_損益計算書_12.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVF_損益計算書_12.作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "   and SVF_損益計算書_12.金額2  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額3  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額4  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額5  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額6  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額7  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額8  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額9  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額10  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額11  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額12  = 0"
	xSql = xSql & "   and SVF_損益計算書_12.金額13  = 0"
	xSql = xSql & "   and RIGHT('0000000' + CONVERT(Varchar, SVF_損益計算書_12.企業CD), 8)"
	xSql = xSql & "   + RIGHT('000' + CONVERT(Varchar, SVF_損益計算書_12.店舗CD), 4)"
	xSql = xSql & "   NOT IN ("
	xSql = xSql & "   SELECT RIGHT('0000000' + CONVERT(Varchar, SVF_損益計算書_12.企業CD), 8)"
	xSql = xSql & "   + RIGHT('000' + CONVERT(Varchar, SVF_損益計算書_12.店舗CD), 4)"
	xSql = xSql & "   FROM SVF_損益計算書_12"
	xSql = xSql & "   WHERE SVF_損益計算書_12.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVF_損益計算書_12.作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "   and (SVF_損益計算書_12.金額2  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額3  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額4  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額5  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額6  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額7  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額8  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額9  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額10  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額11  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額12  <> 0"
	xSql = xSql & "   or  SVF_損益計算書_12.金額13  <> 0)"
	xSql = xSql & "   GROUP BY RIGHT('0000000' + CONVERT(Varchar, SVF_損益計算書_12.企業CD), 8)"
	xSql = xSql & "   + RIGHT('000' + CONVERT(Varchar, SVF_損益計算書_12.店舗CD), 4))"
	
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		xSql = xSql & "   AND SVF_損益計算書_12.店舗CD NOT IN "
		xSql = xSql & "       (" & Request("hidTenpoData") & ")"		
	ELSE
		If Not cfGetTenpoCSV(Request("hidKigyoCd"), Session("LogonId"), 0, Right(Session("PROCID"),1), xKigyoTenpo, true, false, Request("hidBaseDate"), false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit function
		End If

		xSql = xSql & "   AND RIGHT('0000000' + CONVERT(Varchar, SVF_損益計算書_12.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, SVF_損益計算書_12.店舗CD), 4) NOT IN "
		xSql = xSql & "       (" & xKigyoTenpo & ")"		
	END IF
	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdData: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit function
	End If


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afUpdData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If


	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xSql = ""	
	xSql = xSql & "UPDATE SVF_損益計算書_12 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	xSql = xSql & ",企業名称R=WK_企業名称R"
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVF_損益計算書_12 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVF_損益計算書_12.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVF_損益計算書_12.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVF_損益計算書_12.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVF_損益計算書_12.店舗CD"
	xSql = xSql & "   and SVF_損益計算書_12.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVF_損益計算書_12.作成日時  = '" & agstrSysDate & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdData: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit function
	End If
	'総合計レコード企業情報をUPDATE
	xSql = ""	
	xSql = xSql & "UPDATE SVF_損益計算書_12 set "
	xSql = xSql & " 企業CDL=WK_TBL.企業CDL"
	xSql = xSql & ",企業名称L=WK_TBL.企業名称L"
	xSql = xSql & ",企業名称R=WK_TBL.企業名称R"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID"
	xSql = xSql & "       ,作成日時"
	xSql = xSql & "       ,企業CD"
	xSql = xSql & "       ,企業CDL"
	xSql = xSql & "       ,企業名称L"
	xSql = xSql & "       ,企業名称R"
	xSql = xSql & " from SVF_損益計算書_12"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and 作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "   and 店舗CD <> 99999"
	xSql = xSql & " group by SESSIONID"
	xSql = xSql & "       ,作成日時"
	xSql = xSql & "       ,企業CD"
	xSql = xSql & "       ,企業CDL"
	xSql = xSql & "       ,企業名称L"
	xSql = xSql & "       ,企業名称R"
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVF_損益計算書_12.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVF_損益計算書_12.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVF_損益計算書_12.企業CD"
	xSql = xSql & "   and SVF_損益計算書_12.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVF_損益計算書_12.作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "   and SVF_損益計算書_12.店舗CD = 99999"
	'SQL実行	
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdData: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit function
	End If
	
	'対象年月更新
	if cint(Request("Taisho_Month")) = 12 then
		xNenFrom = cstr(Request("Taisho_Year"))
		xGetsuFrom = 1
	else
		xNenFrom = cstr(cint(Request("Taisho_Year"))-1)
		xGetsuFrom = cint(Request("Taisho_Month")) + 1
		
	end if
	
	xSql = ""	
	xSql = xSql & "UPDATE SVF_損益計算書_12 set "
	xSql = xSql & " 対象年月='" & xNenFrom & "年" & right("0" & cstr(xGetsuFrom),2) & "月度～" & Request("Taisho_Year") & "年" & right("0" & cstr(Request("Taisho_Month")),2) & "月度'"
	
	for xIdx = 0 to 11
		if xGetsuFrom + xIdx > 12 then
			xSql = xSql & " ,対象年月" & cstr(xIdx+1) & "='" & xNenFrom + 1 & "年" & right("0" & cstr(xGetsuFrom + xIdx - 12),2) & "月'"
		else
			xSql = xSql & " ,対象年月" & cstr(xIdx+1) & "='" & xNenFrom & "年" & right("0" & cstr(xGetsuFrom + xIdx),2) & "月'"
		end if
	next
	xSql = xSql & " WHERE SVF_損益計算書_12.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVF_損益計算書_12.作成日時  = '" & agstrSysDate & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdData: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit function
	End If

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

	afUpdData = true
	
end function
%>	

<%
sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrSql
	Dim xobjSvf		'帳票エンジン

	'①データベース接続
	call cfConnectDatabase
	
	'②レポート表示
	'SVF作成
	'★★★★ここから★★★★★
	'-----ﾜｰｸ抽出SQL
	apstrSql = "SELECT *"
	apstrSql = apstrSql & ",Right('00000000'+convert(varchar,企業CD),9)+Right('00000'+convert(varchar,店舗CD),5) As 改ページキー"
	apstrSql = apstrSql & " FROM SVF_損益計算書_12"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	apstrSql = apstrSql & " AND 作成日時 = '" & agstrSysDate & "'"
	apstrSql = apstrSql & " ORDER BY case when 企業CD=" & Session("wk_ComCD") & " then 0 else 企業CD end,店舗CD,合計CD,行番号1,行番号2"

	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr070.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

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
	'★★★★ここまで★★★★★

    '③データベース接続解除
	call cfCloseDatabase

	
end sub

%>

<%
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim apstrMonth
Dim apstrRuiDateT
Dim apstrYear

	afGetShimebi = false
	
	'勤怠基本マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月 " _
			 & "FROM M_企業 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,false)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(KESSAN_NOSET)
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			call asErrorHTML(KESSAN_NOSET)
			exit function
		end if
	end select
	
	'月度開始日、月度終了日を求める
	call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
	
	afGetShimebi = true
	
	
End function
%>

<%
function afKamokuChk(apKigyoCd1, apKigyoCd2)
'************************************************************************
'*  関数名　　: function afKamokuChk() 
'*  版数　　　: 001
'*  機能概要　: 前企業データと科目が同じかチェックを行う
'*  引数　　　: 企業CD、比較企業CD
'*  戻り値　　: SQL_NG、SQL_DATA_NONE、SQL_SUCCESS
'*  備考　　　:
'*  更新履歴　: 2010/04/22 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim agstrKamoku()

	afKamokuChk = SQL_NG
	
	'科目マスタからデータ取得
	apstrSql = "SELECT COUNT(*) AS 一致件数,"
	apstrSql = 	apstrSql & " (SELECT COUNT(科目CD)"
	apstrSql = 	apstrSql & "   FROM M_科目"
	apstrSql = 	apstrSql & "   WHERE"
	apstrSql = 	apstrSql & "   企業CD=" & clng(apKigyoCd1) & " AND"
	apstrSql = 	apstrSql & "   経費区分=1"
	apstrSql = 	apstrSql & "  ) AS 件数1,"
	apstrSql = 	apstrSql & " (SELECT COUNT(科目CD)"
	apstrSql = 	apstrSql & "   FROM M_科目"
	apstrSql = 	apstrSql & "   WHERE"
	apstrSql = 	apstrSql & "   企業CD=" & clng(apKigyoCd2) & " AND"
	apstrSql = 	apstrSql & "   経費区分=1"
	apstrSql = 	apstrSql & "  ) AS 件数2"
	apstrSql = 	apstrSql & " FROM "
	apstrSql = 	apstrSql & " (SELECT "
	apstrSql = 	apstrSql & " 科目CD, 集計科目CD, 科目名称, 行番号"
	apstrSql = 	apstrSql & " FROM M_科目"
	apstrSql = 	apstrSql & " WHERE"
	apstrSql = 	apstrSql & " 企業CD=" & clng(apKigyoCd1) & " AND"
	apstrSql = 	apstrSql & " 経費区分=1"
	apstrSql = 	apstrSql & " ) TABLE1"
	apstrSql = 	apstrSql & " INNER JOIN"
	apstrSql = 	apstrSql & " (SELECT "
	apstrSql = 	apstrSql & " 科目CD, 科目名称, 集計科目CD, 行番号"
	apstrSql = 	apstrSql & " FROM M_科目"
	apstrSql = 	apstrSql & " WHERE"
	apstrSql = 	apstrSql & " 企業CD=" & clng(apKigyoCd2) & " AND"
	apstrSql = 	apstrSql & " 経費区分=1"
	apstrSql = 	apstrSql & " ) TABLE2"
	apstrSql = 	apstrSql & " ON (TABLE1.集計科目CD = TABLE2.集計科目CD"
	apstrSql = 	apstrSql & " and TABLE1.科目CD = TABLE2.科目CD"
	apstrSql = 	apstrSql & " and TABLE1.科目名称 = TABLE2.科目名称"
	apstrSql = 	apstrSql & " and TABLE1.行番号 = TABLE2.行番号)"
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrKamoku,false)
	case SQL_NG
	'エラー
		afKamokuChk = SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		afKamokuChk = SQL_DATA_NONE
		call asErrorHTML(KESSAN_NOSET)
		exit function
		
	case SQL_SUCCESS
		if (agstrKamoku(0,0) = agstrKamoku(1,0) and agstrKamoku(0,0) = agstrKamoku(2,0)) then
			afKamokuChk = SQL_SUCCESS
		else
			afKamokuChk = SQL_DATA_NONE
		end if
		exit function
	end select	
	
End function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrMsg  'ｴﾗｰﾒｯｾｰｼﾞ

	'エラー分別
	select case apintError
		case KESSAN_NOSET
			apstrMsg = "決算日が設定されていません"
		case WORK_SET_ERR
			apstrMsg = "WKテーブルの作成に失敗しました"
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

