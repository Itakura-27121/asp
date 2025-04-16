<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2001/12/26 Ver 001 版数を001とする  by 宮城
'*              : 2007/09/03 Rev7.9.3 検索クエリを最適化 by 安倍
'*              : 2010/04/22 Rev 10.4.22 SVF化、FCE･FCR･SVR対応  by Tanaka
'*              : 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 25.04.16 help-13655 損益計算書（店舗別）が出力されない by 高柳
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
//-->
</script>
<%


Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）

Dim agstrNengetu		'年月
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO

Dim agstrSelTenpo		'選択店舗CD
Dim agintSelTenpoCnt	'選択店舗件数
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim aglngHasu			'端数処理
Dim agstrTenpoData
Dim agintTenpoCnt

Dim agstrShimeYM		'在庫締年月
Dim agstrZaikoSQL		'在庫SQL
Dim agstrZaikoRuiSQL	'在庫累計SQL
Dim agintTankaKbn		'在庫単価計算区分

Dim agintNendoFlg		'年度ﾌﾗｸﾞ
Dim agintGetudoFlg      '月度ﾌﾗｸﾞ
Dim agstrKessanM		'決算月
Dim agstrKessanD		'決算日
Dim agstrNensyonichi	'年度の初日
Dim agstrSaisyubi		'年度最終日
Dim agstrNensyotuki		'年度の初月

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim xTenpoAll
Dim xintNoSelect

Dim apstrSysDateTime	'作成日時

Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分(0:-黒字 1:▲赤字)

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrTemp
Dim apstrDay
Dim apstrMonth
Dim apstrDate
Dim apstrNensyoDate
Dim xTenpoAll
Dim xIdx
Dim xIdx2
Dim agstrComp
Dim tempDateF

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()

	agstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	agstrNengetu	= Request("Taisho_Year") & "/" & right("00" & Request("Taisho_Month"),2)
	agstrKessanM    = request("hidKessanM")		'決算月
	agstrKessanD    = request("hidKessanD")		'決算日
	agintNendoFlg   = request("hidNendoFlg")
	agintGetudoFlg  = request("hidGetudoFlg")	
	
	'対象年度取得
	apstrTemp =  cfGetTaisyoNendo(agstrNengetu,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'取得年度から年度開始・終了日取得
	'call csChangeNendo(apstrTemp,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,agstrNensyonichi,agstrSaisyubi)
	
	
	'---------------------------------------------------
	'	①年度/決算月/決算日+1日
	'	②選択年月/決算日+1日
	'		①>②のとき、①-1年/決算月/決算日+1日
	'		①<=②のとき、①/決算月/決算日+1日
	'---------------------------------------------------
	if agstrKessanD = "99" then
		apstrDay = "01"
		apstrMonth = DateAdd("m",1,apstrTemp & "/" & right("00" & cint(agstrKessanM),2) & "/01")
		apstrMonth = right("00" & DatePart("m",apstrMonth),2)
	else
		apstrDay = right("00" & cint(agstrKessanD) + 1,2)
		apstrMonth = right("00" & agstrKessanM,2)
	end if

	apstrNensyoDate = apstrTemp & "/" & apstrMonth & "/" & apstrDay
	apstrDate = agstrNengetu & "/" & apstrDay

	'累計年初日
	if cstr(apstrNensyoDate) > cstr(apstrDate) then
		agstrNensyonichi = DateAdd("yyyy",-1,cdate(apstrNensyoDate))
	else
		agstrNensyonichi = apstrNensyoDate
	end if

	'累計年度初の月
	agstrNensyotuki = apstrTemp & "/" & apstrMonth

	'通常
	if right(session("ProcId"),1) = "0" then
		If Not cfGetTenpoCSV(agintKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoAll, True, True, "", True) Then
			call asMsgHTML("データベースエラー(管理者に問い合わせてください")
			Call csOutputLogTxt(err.number, "Main(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			Exit sub
		end if
	else
		If Not cfGetTenpoCSV(agintKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoAll, false, True, "", True) Then
			call asMsgHTML("データベースエラー(管理者に問い合わせてください")
			Call csOutputLogTxt(err.number, "Main(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			Exit sub
		end if		
	end if

	Redim aparrKigyoLoopDataTbl(0)
	Redim aparrTenpoCSVLoopDataTbl(0)
	'通常
	if right(session("ProcId"),1) = "0" then
		aparrKigyoLoopDataTbl(0) = agintKigyoCd
		aparrTenpoCSVLoopDataTbl(0) = xTenpoAll
	'FCｼﾞｰ、FCｻﾞｰ
	elseif (right(session("ProcId"),1) = "1" or right(session("ProcId"),1) = "2") then
		'企業選択時
		if request("selKigyo") <> "0" then
			xIdx = 0
			xIdx2 = 0
			agstrSelTenpo = ""
			agstrComp = mid(xTenpoAll,1,12)
			aparrKigyoLoopDataTbl(xIdx2) = right("0000000" & request("selKigyo"),8)
			xIdx = instr(xTenpoAll,",")
		
			do while xIdx <> 0
				agstrComp = mid(xTenpoAll,xIdx+1,12)
				if aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8) then
					if agstrSelTenpo = "" then
						agstrSelTenpo = "'" & agstrComp & "'"
					else
						agstrSelTenpo = agstrSelTenpo & ",'" & agstrComp & "'"
					end if
				end if
				xIdx = xIdx + 1
				xIdx = instr(xIdx,xTenpoAll,",")
			loop
			aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
				
		'企業未選択時
		else
			xIdx = 0
			xIdx2 = 0
			agstrSelTenpo = ""
			agstrComp = mid(xTenpoAll,1,12)
			aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
			agstrSelTenpo = "'" & agstrComp & "'"
			xIdx = instr(xTenpoAll,",")
		
			do while xIdx <> 0
				agstrComp = mid(xTenpoAll,xIdx+1,12)
				if aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8) then
					if agstrSelTenpo = "" then
						agstrSelTenpo = "'" & agstrComp & "'"
					else
						agstrSelTenpo = agstrSelTenpo & ",'" & agstrComp & "'"
					end if
				else
					aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
					xIdx2 = xIdx2 + 1
					Redim Preserve aparrKigyoLoopDataTbl(xIdx2)
					Redim Preserve aparrTenpoCSVLoopDataTbl(xIdx2)
					aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
					agstrSelTenpo = "'" & agstrComp & "'"
				end if
				xIdx = xIdx + 1
				xIdx = instr(xIdx,xTenpoAll,",")
			loop
			aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
		end if
	'SVR
	elseif right(session("ProcId"),1) = "3" then
		xIdx = 0
		xIdx2 = 0
		agstrSelTenpo = ""
		agstrComp = mid(xTenpoAll,1,12)
		aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
		agstrSelTenpo = "'" & agstrComp & "'"
		xIdx = instr(xTenpoAll,",")
	
		do while xIdx <> 0
			agstrComp = mid(xTenpoAll,xIdx+1,12)
			if aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8) then
				if agstrSelTenpo = "" then
					agstrSelTenpo = "'" & agstrComp & "'"
				else
					agstrSelTenpo = agstrSelTenpo & ",'" & agstrComp & "'"
				end if
			else
				aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
				xIdx2 = xIdx2 + 1
				Redim Preserve aparrKigyoLoopDataTbl(xIdx2)
				Redim Preserve aparrTenpoCSVLoopDataTbl(xIdx2)
				aparrKigyoLoopDataTbl(xIdx2) = left(trim(agstrComp),8)
'''				agstrSelTenpo = agstrComp
				agstrSelTenpo = "'" & agstrComp & "'"
			end if
			xIdx = xIdx + 1
			xIdx = instr(xIdx,xTenpoAll,",")
			agstrComp = ""
		loop
		aparrTenpoCSVLoopDataTbl(xIdx2) = agstrSelTenpo
		
	end if
	
	tempDateF = ""

	apstrSysDateTime = cfSetDatetime()

	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(3)
	'DB接続
	call cfConnectDatabase
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDateTime)
	End If

	'帳票ﾏｲﾅｽ表示区分取得
	If afGetMinusDisplayKbn() = False Then Exit Sub

	xintNoSelect = 1
	For xIdx = 0 To ubound(aparrKigyoLoopDataTbl)
		agintKigyoCd = clng(aparrKigyoLoopDataTbl(xIdx))
		agstrTenpoData = aparrTenpoCSVLoopDataTbl(xIdx)

		'締日取得
		if not afGetShimebi then exit sub

		'SVR時、総合計出力判断
		if right(session("ProcId"),1) = "3" and tempDateF <> "" then
			if tempDateF <> agstrDateF then
				xintNoSelect = 0
			end if
		else
			tempDateF = agstrDateF
		end if

		'在庫SQL作成
		if not afSetZaikoSQL then exit sub
	
		if not afGetData then exit sub
	Next
	Call csSetPGSTATUS_Bar(10)

	if not afUpdData then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

	Call csSetPGSTATUS_Bar(4)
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
			Call csOutputLogTxt(Err.Number, "afGetMinusDisplayKbn: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
			Exit function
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
function afSetZaikoSQL()
'************************************************************************
'*  関数名　　: sub afSetZaikoSQL()
'*  版数　　　: 001
'*  機能概要　: 在庫SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/26 Ver 001 版数を001とする  by 宮城
'*            : Rev 25.04.16 help-13655 損益計算書（店舗別）が出力されない by 高柳
'************************************************************************
Dim apstrField
Dim apstrFieldSec
Dim apstrSQLSec
Dim apstrSQLThr
Dim apintidx
Dim apstrZaikoYM

	afSetZaikoSQL = false
	
	agstrSQL = "select 締年月 from M_在庫ｺﾝﾄﾛｰﾙ where 企業CD = " & agintKigyoCd
	select case cfGetSearchData(agstrSql,agstrShimeYM,false)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		exit function
	case SQL_DATA_NONE,SQL_SUCCESS
		if agstrShimeYM <> "" then
		else
			agstrShimeYM = 0
		end if
		agstrSQL = "select max(年月) from G_在庫F where 企業CD = " & agintKigyoCd
		select case cfGetSearchData(agstrSql,apstrZaikoYM,false)
		case SQL_NG
		'エラー
			call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
			exit function
		case SQL_DATA_NONE
			apstrZaikoYM = 0
		end select
	end select
	
	agstrZaikoSQL = ""
	
	'在庫SQL
	agstrZaikoSQL = "select 企業CD,店舗CD,"
	agstrZaikoSQL = agstrZaikoSQL & "sum(((case when 当月売上出庫数 is null then 0 else 当月売上出庫数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月入力出庫数 is null then 0 else 当月入力出庫数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月移動出庫数 is null then 0 else 当月移動出庫数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月ﾒﾆｭｰ廃棄数 is null then 0 else 当月ﾒﾆｭｰ廃棄数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月食材廃棄数 is null then 0 else 当月食材廃棄数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月棚卸出庫数 is null then 0 else 当月棚卸出庫数 end) "
	agstrZaikoSQL = agstrZaikoSQL & " - (case when 当月本部移動入庫数 is null then 0 else 当月本部移動入庫数 end "
	agstrZaikoSQL = agstrZaikoSQL & " + case when 当月移動入庫数 is null then 0 else 当月移動入庫数 end)) "		
	if agintTankaKbn = 0 then
		agstrZaikoSQL = agstrZaikoSQL & " * case when 当月末最終仕入単価 is null then 0 else 当月末最終仕入単価 end)"
	else
		agstrZaikoSQL = agstrZaikoSQL & " * case when 当月末月別総平均単価 is null then 0 else 当月末月別総平均単価 end)"
	end if
		
	'在庫累計SQL←在庫SQL
	agstrZaikoRuiSQL = agstrZaikoSQL	
		
	agstrZaikoSQL = agstrZaikoSQL & " as 売上原価金額 from G_在庫履歴F "

'' chg-sta	
''	agstrZaikoSQL = agstrZaikoSQL & " inner join ( (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 where 企業CD = " & agintKigyoCd & ") as M_企業食材 "
''	agstrZaikoSQL = agstrZaikoSQL & " inner join ( (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 where 企業CD = " & agintKigyoCd & ") as M_大分類 "
''	agstrZaikoSQL = agstrZaikoSQL & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分<>1 and 企業CD = " & agintKigyoCd & ") as M_科目 on"
	agstrZaikoSQL = agstrZaikoSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrZaikoSQL = agstrZaikoSQL & " inner join (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 "
	agstrZaikoSQL = agstrZaikoSQL & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分<>1) as M_科目 on"
'' chg-end
	agstrZaikoSQL = agstrZaikoSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrZaikoSQL = agstrZaikoSQL & " and M_科目.科目CD = M_大分類.科目CD ) as M_大分類"			
	agstrZaikoSQL = agstrZaikoSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrZaikoSQL = agstrZaikoSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrZaikoSQL = agstrZaikoSQL & " on G_在庫履歴F.企業CD = M_企業食材.code "
	agstrZaikoSQL = agstrZaikoSQL & " and G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD "
	
	agstrZaikoSQL = agstrZaikoSQL & " where 年月 = '" & agstrNengetu & "'"
'' add-sta
'	agstrZaikoSQL = agstrZaikoSQL & " and G_在庫履歴F.企業CD = " & agintKigyoCd 
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrZaikoSQL = agstrZaikoSQL & "   AND G_在庫履歴F.企業CD = " & agintKigyoCd 
		agstrZaikoSQL = agstrZaikoSQL & "   AND G_在庫履歴F.店舗CD IN "
		agstrZaikoSQL = agstrZaikoSQL & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrZaikoSQL = agstrZaikoSQL & "   AND RIGHT('0000000' + CONVERT(Varchar, G_在庫履歴F.企業CD), 8)"
		agstrZaikoSQL = agstrZaikoSQL & "       + RIGHT('000' + CONVERT(Varchar, G_在庫履歴F.店舗CD), 4) IN "
		agstrZaikoSQL = agstrZaikoSQL & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrZaikoSQL = agstrZaikoSQL & " group by G_在庫履歴F.企業CD,店舗CD "
	
	'在庫履歴の累計を取得
	apstrSQLThr = agstrZaikoRuiSQL
	
	'在庫累計SQL
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " as 売上原価金額累計 from G_在庫履歴F "

'' chg-sta	
''	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join ( (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 where 企業CD = " & agintKigyoCd & ") as M_企業食材 "
''	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join ( (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 where 企業CD = " & agintKigyoCd & ") as M_大分類 "
''	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分<>1 and 企業CD = " & agintKigyoCd & ") as M_科目 on"
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分 <>1) as M_科目 on"
'' chg-end
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " and M_科目.科目CD = M_大分類.科目CD ) as M_大分類"			
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " on G_在庫履歴F.企業CD = M_企業食材.code "
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " and G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD "
	
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " where 年月 <= '" & agstrNengetu & "'"
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " and 年月 >= '" & agstrNensyotuki & "'"
'' add-sta
'	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " and G_在庫履歴F.企業CD = " & agintKigyoCd 
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "   AND G_在庫履歴F.企業CD = " & agintKigyoCd
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "   AND G_在庫履歴F.店舗CD IN "
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "   AND RIGHT('0000000' + CONVERT(Varchar, G_在庫履歴F.企業CD), 8)"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "       + RIGHT('000' + CONVERT(Varchar, G_在庫履歴F.店舗CD), 4) IN "
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrZaikoRuiSQL = agstrZaikoRuiSQL & " group by G_在庫履歴F.企業CD,店舗CD "
		
	if agstrShimeYM < agstrNengetu then
	
		agstrZaikoSQL = ""
		
		'在庫履歴の累計
		apstrSQLThr = apstrSQLThr & " as 売上原価金額 from G_在庫履歴F "
		
'' chg-sta
''		apstrSQLThr = apstrSQLThr & " inner join ( (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 where 企業CD = " & agintKigyoCd & ") as M_企業食材 "
''		apstrSQLThr = apstrSQLThr & " inner join ( (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 where 企業CD = " & agintKigyoCd & ") as M_大分類 "
''		apstrSQLThr = apstrSQLThr & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分<>1 and 企業CD = " & agintKigyoCd & ") as M_科目 on"
		apstrSQLThr = apstrSQLThr & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
		apstrSQLThr = apstrSQLThr & " inner join (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 "
		apstrSQLThr = apstrSQLThr & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分 <>1) as M_科目 on"
'' chg-end
		apstrSQLThr = apstrSQLThr & " M_科目.企業CD = M_大分類.企業CD "
		apstrSQLThr = apstrSQLThr & " and M_科目.科目CD = M_大分類.科目CD ) as M_大分類"			
		apstrSQLThr = apstrSQLThr & " on M_企業食材.企業CD = M_大分類.企業CD "
		apstrSQLThr = apstrSQLThr & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
		apstrSQLThr = apstrSQLThr & " on G_在庫履歴F.企業CD = M_企業食材.code "
		apstrSQLThr = apstrSQLThr & " and G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD "
		
		apstrSQLThr = apstrSQLThr & " where 年月 <= '" & agstrNengetu & "'"
		apstrSQLThr = apstrSQLThr & " and 年月 >= '" & agstrNensyotuki & "'"
'' add-sta
'		apstrSQLThr = apstrSQLThr & " and G_在庫履歴F.企業CD = " & agintKigyoCd 
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		apstrSQLThr = apstrSQLThr & "   AND G_在庫履歴F.企業CD = " & agintKigyoCd
		apstrSQLThr = apstrSQLThr & "   AND G_在庫履歴F.店舗CD IN "
		apstrSQLThr = apstrSQLThr & "       (" & agstrTenpoData & ")"		
	ELSE
		apstrSQLThr = apstrSQLThr & "   AND RIGHT('0000000' + CONVERT(Varchar, G_在庫履歴F.企業CD), 8)"
		apstrSQLThr = apstrSQLThr & "       + RIGHT('000' + CONVERT(Varchar, G_在庫履歴F.店舗CD), 4) IN "
		apstrSQLThr = apstrSQLThr & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
		apstrSQLThr = apstrSQLThr & " group by G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD "
		
		if apstrZaikoYM = agstrNengetu then
			'在庫当月参照
			apstrField = "当月"
			apstrFieldSec = "翌月"
		else
			if format(dateadd("m",1,apstrZaikoYM),"yyyy/mm") = agstrNengetu then
				'在庫翌月参照
				apstrField = "翌月"
				apstrFieldSec = "当月"
			else
				'在庫ファイル無し
				apstrZaikoYM = 0
				apstrField = "当月"
				apstrFieldSec = "翌月"
			end if
		end if
		
		for apintidx = 0 to 1
			if apintidx = 1 then
				apstrField = apstrFieldSec
			end if
			
			apstrSQLSec = "select 企業CD,店舗CD,"
			apstrSQLSec = apstrSQLSec & "sum((case when " & apstrField & "移動出庫金額 is null then 0 else " & apstrField & "移動出庫金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "売上出庫金額 is null then 0 else " & apstrField & "売上出庫金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "入力出庫金額 is null then 0 else " & apstrField & "入力出庫金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "ﾒﾆｭｰ廃棄金額 is null then 0 else " & apstrField & "ﾒﾆｭｰ廃棄金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "食材廃棄金額 is null then 0 else " & apstrField & "食材廃棄金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "棚卸出庫金額 is null then 0 else " & apstrField & "棚卸出庫金額 end )"
			apstrSQLSec = apstrSQLSec & " - (case when " & apstrField & "本部移動入庫金額 is null then 0 else " & apstrField & "本部移動入庫金額 end "
			apstrSQLSec = apstrSQLSec & " + case when " & apstrField & "移動入庫金額 is null then 0 else " & apstrField & "移動入庫金額 end))"
			apstrSQLSec = apstrSQLSec & " as 売上原価金額 from G_在庫F "
			
			apstrSQLSec = apstrSQLSec & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
			apstrSQLSec = apstrSQLSec & " inner join (select M_大分類.企業CD,M_大分類.科目CD,M_大分類.大分類CD from M_大分類 "
			apstrSQLSec = apstrSQLSec & " inner join (select M_科目.企業CD,M_科目.科目CD from M_科目 where 経費区分<>1) as M_科目 on"
			apstrSQLSec = apstrSQLSec & " M_科目.企業CD = M_大分類.企業CD "
			apstrSQLSec = apstrSQLSec & " and M_科目.科目CD = M_大分類.科目CD ) as M_大分類"			
			apstrSQLSec = apstrSQLSec & " on M_企業食材.企業CD = M_大分類.企業CD "
			apstrSQLSec = apstrSQLSec & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
			apstrSQLSec = apstrSQLSec & " on G_在庫F.企業CD = M_企業食材.code "
			apstrSQLSec = apstrSQLSec & " and G_在庫F.企業食材CD = M_企業食材.企業食材CD "
			
			apstrSQLSec = apstrSQLSec & " where 年月 = '" & apstrZaikoYM & "'"
'' add-sta
'			apstrSQLSec = apstrSQLSec & " and G_在庫F.企業CD = " & agintKigyoCd 
			'通常
			IF right(session("ProcId"),1) = "0" THEN
				apstrSQLSec = apstrSQLSec & "   AND G_在庫F.企業CD = " & agintKigyoCd 
				apstrSQLSec = apstrSQLSec & "   AND G_在庫F.店舗CD IN "
				apstrSQLSec = apstrSQLSec & "       (" & agstrTenpoData & ")"		
			ELSE
				apstrSQLSec = apstrSQLSec & "   AND RIGHT('0000000' + CONVERT(Varchar, G_在庫F.企業CD), 8)"
				apstrSQLSec = apstrSQLSec & "       + RIGHT('000' + CONVERT(Varchar, G_在庫F.店舗CD), 4) IN "
				apstrSQLSec = apstrSQLSec & "       (" & agstrTenpoData & ")"		
			END IF
'' add-end
			apstrSQLSec = apstrSQLSec & " group by G_在庫F.企業CD,G_在庫F.店舗CD "
			
			if apintidx = 0 then
				agstrZaikoSQL = apstrSQLSec
			end if
			
			'当月指定の時は翌月データを取得しないように・・・
			if apstrZaikoYM = agstrNengetu then apstrZaikoYM = 0
		next
		
		agstrZaikoRuiSQL = "select 企業CD,店舗CD,sum(売上原価金額累計) as 売上原価金額累計 from ("
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & "select case when aaa.企業CD is null then case when bbb.企業CD is null then ccc.企業CD else bbb.企業CD end else aaa.企業CD end as 企業CD"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & ",case when aaa.店舗CD is null then case when bbb.店舗CD is null then ccc.店舗CD else bbb.店舗CD end else aaa.店舗CD end as 店舗CD "
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " ,case when aaa.売上原価金額 is null then 0 else aaa.売上原価金額 end"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " + case when bbb.売上原価金額 is null then 0 else bbb.売上原価金額 end"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " + case when ccc.売上原価金額 is null then 0 else ccc.売上原価金額 end as 売上原価金額累計"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " from (" & agstrZaikoSQL & ") as aaa"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " full outer join (" & apstrSQLSec & ") as bbb on"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " aaa.企業CD = bbb.企業CD and aaa.店舗CD = bbb.店舗CD"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " full outer join (" & apstrSQLThr & ") as ccc on"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " aaa.企業CD = ccc.企業CD and aaa.店舗CD = ccc.店舗CD"
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " ) as Ruikei "
		agstrZaikoRuiSQL = agstrZaikoRuiSQL & " group by 企業CD,店舗CD"
		
	end if
		
	afSetZaikoSQL = true
	
end function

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
	
	'実績のない閉店店舗データを削除する	
	If Not cfGetTenpoCSV(Request("hidKigyoCd"), Session("LogonId"), 0, Right(Session("PROCID"),1), xKigyoTenpo, true, false, Request("hidBaseDate"), false) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		Exit function
	End If

	xSql = ""	
	xSql = xSql & "DELETE FROM SVF_損益計算書店舗別 "
	xSql = xSql & " WHERE SVF_損益計算書店舗別.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   and SVF_損益計算書店舗別.作成日時  = '" & apstrSysDateTime & "'"
	xSql = xSql & "   and SVF_損益計算書店舗別.売上金額  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.売上累計  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.人件費金額  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.人件費累計  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.販売管理費金額  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.販売管理費累計  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.売上原価金額  = 0"
	xSql = xSql & "   and SVF_損益計算書店舗別.売上原価累計  = 0"
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		xSql = xSql & "   AND SVF_損益計算書店舗別.店舗CD NOT IN "
		xSql = xSql & "       (" & xKigyoTenpo & ")"		
	ELSE

		xSql = xSql & "   AND RIGHT('0000000' + CONVERT(Varchar, SVF_損益計算書店舗別.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, SVF_損益計算書店舗別.店舗CD), 4) NOT IN "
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
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		Exit function
	End If


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		Exit Function
	End If


	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xSql = ""	
	xSql = xSql & "UPDATE SVF_損益計算書店舗別 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	xSql = xSql & ",企業名称R=WK_企業名称R"
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVF_損益計算書店舗別 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVF_損益計算書店舗別.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVF_損益計算書店舗別.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVF_損益計算書店舗別.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVF_損益計算書店舗別.店舗CD"
	xSql = xSql & "   and SVF_損益計算書店舗別.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   and SVF_損益計算書店舗別.作成日時  = '" & apstrSysDateTime & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdData: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		Exit function
	End If

	afUpdData = true
	
end function

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrWhereTenpo
Dim apstrNenmatu
Dim apintidx

Dim apstrZenDateT

Dim xCnt

	afGetData = false
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'対象年月日の一ヶ月前を算出(累計用)
	apstrZenDateT = Format(Dateadd("m",-1,agstrDateT),"yyyy/mm/dd")

	'該当データチェック

'Ins Hayashida 2002/04/01 人件費区分=1の科目が経費実績ﾌｧｲﾙがあるとき、金額を表示する

	agstrsql = ""
	agstrsql = agstrsql & " insert into SVF_損益計算書店舗別 ("
	agstrsql = agstrsql & " sessionid,"
	agstrsql = agstrsql & " 作成日時,"
	agstrsql = agstrsql & " 業態CD,"
	agstrsql = agstrsql & " 業態名称,"
	agstrsql = agstrsql & " 企業CD,"
	agstrsql = agstrsql & " 店舗CD,"
	agstrsql = agstrsql & " 店舗名称,"
	agstrsql = agstrsql & " 対象年月,"
	agstrsql = agstrsql & " 検索条件,"
	agstrsql = agstrsql & " 売上金額,"
	agstrsql = agstrsql & " 売上累計,"
	agstrsql = agstrsql & " 人件費金額,"
	agstrsql = agstrsql & " 人件費累計,"
	agstrsql = agstrsql & " 販売管理費金額,"
	agstrsql = agstrsql & " 販売管理費累計,"
	agstrsql = agstrsql & " 売上原価金額,"
	agstrsql = agstrsql & " 売上原価累計"
	agstrsql = agstrsql & " )"	
	agstrsql = agstrsql & " select '" & Session.SessionID & "',"
	agstrsql = agstrsql & " '" & apstrSysDateTime & "'," 
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " M_業態.業態CD,M_業態.業態名称,"
	else
		agstrsql = agstrsql & " M_地区.地区CD,M_地区.地区名称,"
	end if
	agstrsql = agstrsql & " M_店舗.企業CD,"
	agstrsql = agstrsql & " M_店舗.店舗CD,M_店舗.店舗名称,"
	agstrsql = agstrsql & " '" & left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度',"
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " '業態別',"
	else
		agstrsql = agstrsql & " '地区別',"
	end if
	agstrsql = agstrsql & " case when A_日別売上F.純売上 is null then 0 else A_日別売上F.純売上 end as 純売上,"
	agstrsql = agstrsql & " case when A_日別累計売上F.純売上累計 is null then 0 else A_日別累計売上F.純売上累計 end as 純売上累計,"
	agstrsql = agstrsql & " case when B_日別実働時間F.人件費 is null then 0 else B_日別実働時間F.人件費 end as 人件費,"
'	agstrsql = agstrsql & " case when B_日別実働累計時間F.人件費累計 is null then 0 else B_日別実働累計時間F.人件費累計 end as 人件費累計,"

'Ins Hayashida -S-
	agstrsql = agstrsql & " case when B_日別実働時間F.人件費 + B_日別実働累計時間F.人件費累計 is null then 0"
	agstrsql = agstrsql & " else B_日別実働時間F.人件費 + B_日別実働累計時間F.人件費累計 end as 人件費累計,"
'Ins Hayashida -E-


	agstrsql = agstrsql & " case when F_経費実績F.実績金額 is null then 0 else F_経費実績F.実績金額 end as 実績金額,"
	agstrsql = agstrsql & " case when F_経費実績累計F.実績金額累計 is null then 0 else F_経費実績累計F.実績金額累計 end as 実績金額累計,"
	agstrsql = agstrsql & " case when 在庫.売上原価金額 is null then 0 else 在庫.売上原価金額 end as 売上原価金額,"
	agstrsql = agstrsql & " case when 在庫累計.売上原価金額累計 is null then 0 else 在庫累計.売上原価金額累計 end as 売上原価金額累計"
'' chg-sta 
'	agstrsql = agstrsql & " from (select * from M_店舗 where 企業CD = " & agintKigyoCd & ") as M_店舗 "
	agstrsql = agstrsql & " from (select * from M_店舗 "
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   WHERE M_店舗.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and   M_店舗.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrsql = agstrsql & "   WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
	agstrsql = agstrsql & " ) as M_店舗 "
''	agstrsql = agstrsql & " from M_店舗 "
'' chg-end
	agstrsql = agstrsql & " left join "
	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(純売上) as 純売上"
	agstrsql = agstrsql & " from A_日別売上F"
	agstrsql = agstrsql & " where 売上日 >= '" & agstrDateF & "'"
	agstrsql = agstrsql & " and 売上日 <= '" & agstrDateT & "'"
'' add-sta
'	agstrsql = agstrsql & " and 企業CD = " & agintKigyoCd
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   and (A_日別売上F.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and  A_日別売上F.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & "))"		
	ELSE
		agstrsql = agstrsql & "   and RIGHT('0000000' + CONVERT(Varchar, A_日別売上F.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, A_日別売上F.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrsql = agstrsql & " group by 企業CD,店舗CD) as A_日別売上F on"
	agstrsql = agstrsql & " M_店舗.企業CD = A_日別売上F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = A_日別売上F.店舗CD"
	agstrsql = agstrsql & " left join"
	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(純売上) as 純売上累計"
	agstrsql = agstrsql & " from A_日別売上F"
	agstrsql = agstrsql & " where 売上日 >= '" & agstrNensyonichi & "'"
	agstrsql = agstrsql & " and 売上日 <= '" & agstrDateT & "'"
'' add-sta
'	agstrsql = agstrsql & " and 企業CD = " & agintKigyoCd
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   and (A_日別売上F.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and  A_日別売上F.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & "))"		
	ELSE
		agstrsql = agstrsql & "   and RIGHT('0000000' + CONVERT(Varchar, A_日別売上F.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, A_日別売上F.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrsql = agstrsql & " group by 企業CD,店舗CD) as A_日別累計売上F on"
	agstrsql = agstrsql & " M_店舗.企業CD = A_日別累計売上F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = A_日別累計売上F.店舗CD"

'Ins Hayashida -S-
'	agstrsql = agstrsql & " left join "
'	agstrsql = agstrsql & " (select 人件費.企業CD,人件費.店舗CD,人件費.人件費"
'	agstrsql = agstrsql & " from"
'	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(人件費) as 人件費"
'	agstrsql = agstrsql & " from B_日別実働時間F"
'	agstrsql = agstrsql & " where 年月日 >= '" & agstrDateF & "'"
'	agstrsql = agstrsql & " and 年月日 <= '" & agstrDateT & "'"
'	agstrsql = agstrsql & " group by 企業CD,店舗CD) as 人件費"
'	agstrsql = agstrsql & " inner join"
'	agstrsql = agstrsql & " (select F_経費実績F.企業CD,F_経費実績F.店舗CD"
'	agstrsql = agstrsql & " from F_経費実績F inner join M_科目 on"
'	agstrsql = agstrsql & " (F_経費実績F.企業CD = M_科目.企業CD) and"
'	agstrsql = agstrsql & " (F_経費実績F.科目CD = M_科目.科目CD)"
'	agstrsql = agstrsql & " where F_経費実績F.年月日 >= '" & agstrDateF & "'"
'	agstrsql = agstrsql & " and F_経費実績F.年月日 <= '" & agstrDateT & "'"
'	agstrsql = agstrsql & " and M_科目.人件費区分=1"
'	agstrsql = agstrsql & " group by F_経費実績F.企業CD, F_経費実績F.店舗CD) 人件費区分科目 on" 
'	agstrsql = agstrsql & " (人件費.店舗CD = 人件費区分科目.店舗CD) and" 
'	agstrsql = agstrsql & " (人件費.企業CD = 人件費区分科目.企業CD)) as B_日別実働時間F on"
'	agstrsql = agstrsql & " M_店舗.企業CD = B_日別実働時間F.企業CD"
'	agstrsql = agstrsql & " and M_店舗.店舗CD = B_日別実働時間F.店舗CD"
'Ins Hayashida -E-
	agstrsql = agstrsql & " left join "
	agstrsql = agstrsql & " (select M_店舗.企業CD,M_店舗.店舗CD,"
	agstrsql = agstrsql & " case when 人件費区分科目.人件費 is null then isnull(人件費.人件費,0) else 人件費区分科目.人件費 end as 人件費"
'' chg-sta
'	agstrsql = agstrsql & " from (select * from M_店舗 where 企業CD = " & agintKigyoCd & ") as M_店舗 left join "
	agstrsql = agstrsql & " from (select * from M_店舗 "
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   where M_店舗.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and M_店舗.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrsql = agstrsql & "   where RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
	agstrsql = agstrsql & " ) as M_店舗 left join "
''	agstrsql = agstrsql & " from M_店舗 left join"
'' chg-end
	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(人件費) as 人件費"
	agstrsql = agstrsql & " from B_日別実働時間F"
	agstrsql = agstrsql & " where 年月日 >= '" & agstrDateF & "'"
	agstrsql = agstrsql & " and 年月日 <= '" & agstrDateT & "'"
'' add-sta
'	agstrsql = agstrsql & " and 企業CD = " & agintKigyoCd
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   and (B_日別実働時間F.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and B_日別実働時間F.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & "))"		
	ELSE
		agstrsql = agstrsql & "   and RIGHT('0000000' + CONVERT(Varchar, B_日別実働時間F.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, B_日別実働時間F.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrsql = agstrsql & " group by 企業CD,店舗CD) as 人件費"
	agstrsql = agstrsql & " on M_店舗.企業CD=人件費.企業CD AND M_店舗.店舗CD=人件費.店舗CD"
	agstrsql = agstrsql & " left join (select F_経費実績F.企業CD,F_経費実績F.店舗CD,sum(実績金額) AS 人件費"
	agstrsql = agstrsql & " from F_経費実績F inner join M_科目 on"
	agstrsql = agstrsql & " F_経費実績F.企業CD = M_科目.企業CD and"
	agstrsql = agstrsql & " F_経費実績F.科目CD = M_科目.科目CD "
	agstrsql = agstrsql & " where F_経費実績F.年月日 >= '" & agstrDateF & "'"
	agstrsql = agstrsql & " and F_経費実績F.年月日 <= '" & agstrDateT & "'"
	agstrsql = agstrsql & " and M_科目.人件費区分=1"
	agstrsql = agstrsql & " group by F_経費実績F.企業CD, F_経費実績F.店舗CD) 人件費区分科目 on" 
	agstrsql = agstrsql & " M_店舗.店舗CD = 人件費区分科目.店舗CD and" 
	agstrsql = agstrsql & " M_店舗.企業CD = 人件費区分科目.企業CD) as B_日別実働時間F on"
	agstrsql = agstrsql & " M_店舗.企業CD = B_日別実働時間F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = B_日別実働時間F.店舗CD"

'	agstrsql = agstrsql & " left join "
'	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(人件費) as 人件費"
'	agstrsql = agstrsql & " from B_日別実働時間F"
'	agstrsql = agstrsql & " where 年月日 >= '" & agstrDateF & "'"
'	agstrsql = agstrsql & " and 年月日 <= '" & agstrDateT & "'"
'	agstrsql = agstrsql & " group by 企業CD,店舗CD) as B_日別実働時間F on"
'	agstrsql = agstrsql & " M_店舗.企業CD = B_日別実働時間F.企業CD"
'	agstrsql = agstrsql & " and M_店舗.店舗CD = B_日別実働時間F.店舗CD"
'	agstrsql = agstrsql & " left join "
'	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(人件費) as 人件費累計"
'	agstrsql = agstrsql & " from B_日別実働時間F"
'	agstrsql = agstrsql & " where 年月日 >= '" & agstrNensyonichi & "'"
'	agstrsql = agstrsql & " and 年月日 <= '" & apstrZenDateT & "'"
'	agstrsql = agstrsql & " group by 企業CD,店舗CD) as B_日別実働累計時間F on"
'	agstrsql = agstrsql & " M_店舗.企業CD = B_日別実働累計時間F.企業CD"
'	agstrsql = agstrsql & " and M_店舗.店舗CD = B_日別実働累計時間F.店舗CD"
	
	agstrsql = agstrsql & " left join "
	agstrsql = agstrsql & " (select M_店舗.企業CD,M_店舗.店舗CD,"
	agstrsql = agstrsql & " case when 人件費区分科目.人件費 is null then isnull(人件費.人件費,0) else 人件費区分科目.人件費 end as 人件費累計"
'' chg-sta
'	agstrsql = agstrsql & " from (select * from M_店舗 where 企業CD = " & agintKigyoCd & ") as M_店舗 left join "
	agstrsql = agstrsql & " from (select * from M_店舗 "
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   where M_店舗.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and M_店舗.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrsql = agstrsql & "   where RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
	agstrsql = agstrsql & " ) as M_店舗 left join "
''	agstrsql = agstrsql & " from M_店舗 left join"
'' chg-end
	agstrsql = agstrsql & " (select 企業CD,店舗CD,sum(人件費) as 人件費"
	agstrsql = agstrsql & " from B_日別実働時間F"
	agstrsql = agstrsql & " where 年月日 >= '" & agstrNensyonichi & "'"
	agstrsql = agstrsql & " and 年月日 <= '" & apstrZenDateT & "'"
'' add-sta
'	agstrsql = agstrsql & " and 企業CD = " & agintKigyoCd
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   and (B_日別実働時間F.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and  B_日別実働時間F.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & "))"		
	ELSE
		agstrsql = agstrsql & "   and RIGHT('0000000' + CONVERT(Varchar, B_日別実働時間F.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, B_日別実働時間F.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF
'' add-end
	agstrsql = agstrsql & " group by 企業CD,店舗CD) as 人件費"
	agstrsql = agstrsql & " on M_店舗.企業CD=人件費.企業CD AND M_店舗.店舗CD=人件費.店舗CD"
	agstrsql = agstrsql & " left join (select F_経費実績F.企業CD,F_経費実績F.店舗CD,sum(実績金額) AS 人件費"
	agstrsql = agstrsql & " from F_経費実績F inner join M_科目 on"
	agstrsql = agstrsql & " F_経費実績F.企業CD = M_科目.企業CD and"
	agstrsql = agstrsql & " F_経費実績F.科目CD = M_科目.科目CD "
	agstrsql = agstrsql & " where F_経費実績F.年月日 >= '" & agstrNensyonichi & "'"
	agstrsql = agstrsql & " and F_経費実績F.年月日 <= '" & apstrZenDateT & "'"
	agstrsql = agstrsql & " and M_科目.人件費区分=1"
	agstrsql = agstrsql & " group by F_経費実績F.企業CD, F_経費実績F.店舗CD) 人件費区分科目 on" 
	agstrsql = agstrsql & " M_店舗.店舗CD = 人件費区分科目.店舗CD and" 
	agstrsql = agstrsql & " M_店舗.企業CD = 人件費区分科目.企業CD) as B_日別実働累計時間F on"
	agstrsql = agstrsql & " M_店舗.企業CD = B_日別実働累計時間F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = B_日別実働累計時間F.店舗CD"
	
	agstrsql = agstrsql & " left join"
	agstrsql = agstrsql & " (select F_経費実績F.企業CD,F_経費実績F.店舗CD,sum(実績金額) as 実績金額"
	agstrsql = agstrsql & " from F_経費実績F"
	agstrsql = agstrsql & " inner join M_科目 on"
	agstrsql = agstrsql & " F_経費実績F.企業CD = M_科目.企業CD"
	agstrsql = agstrsql & " and F_経費実績F.科目CD = M_科目.科目CD "
	agstrsql = agstrsql & " where 年月日 >= '" & agstrDateF & "'"
	agstrsql = agstrsql & " and 年月日 <= '" & agstrDateT & "'"
	agstrsql = agstrsql & " and M_科目.経費区分 = 1"
	agstrsql = agstrsql & " and M_科目.人件費区分 = 0"
	agstrsql = agstrsql & " group by F_経費実績F.企業CD,F_経費実績F.店舗CD) as F_経費実績F on"
	agstrsql = agstrsql & " M_店舗.企業CD = F_経費実績F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = F_経費実績F.店舗CD"
	agstrsql = agstrsql & " left join"
	agstrsql = agstrsql & " (select F_経費実績F.企業CD,F_経費実績F.店舗CD,sum(実績金額) as 実績金額累計"
	agstrsql = agstrsql & " from F_経費実績F"
	agstrsql = agstrsql & " inner join M_科目 on"
	agstrsql = agstrsql & " F_経費実績F.企業CD = M_科目.企業CD"
	agstrsql = agstrsql & " and F_経費実績F.科目CD = M_科目.科目CD "
	agstrsql = agstrsql & " where 年月日 >=  '" & agstrNensyonichi & "'"
	agstrsql = agstrsql & " and 年月日 <= '" & agstrDateT & "'"
	agstrsql = agstrsql & " and M_科目.経費区分 = 1"
	agstrsql = agstrsql & " and M_科目.人件費区分 = 0"
	agstrsql = agstrsql & " group by F_経費実績F.企業CD,F_経費実績F.店舗CD) as F_経費実績累計F on"
	agstrsql = agstrsql & " M_店舗.企業CD = F_経費実績累計F.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = F_経費実績累計F.店舗CD"
	agstrsql = agstrsql & " left join"
	agstrsql = agstrsql & " (" & agstrZaikoSQL & ") as 在庫 on"
	agstrsql = agstrsql & " M_店舗.企業CD = 在庫.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = 在庫.店舗CD"
	agstrsql = agstrsql & " left join"
	agstrsql = agstrsql & " (" & agstrZaikoRuiSQL & ") as 在庫累計 on"
	agstrsql = agstrsql & " M_店舗.企業CD = 在庫累計.企業CD"
	agstrsql = agstrsql & " and M_店舗.店舗CD = 在庫累計.店舗CD"
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " left join M_業態 on"
		agstrsql = agstrsql & " M_店舗.企業CD = M_業態.企業CD"
		agstrsql = agstrsql & " and M_店舗.業態CD = M_業態.業態CD"
	else
		agstrsql = agstrsql & " left join M_地区 on"
		agstrsql = agstrsql & " M_店舗.企業CD = M_地区.企業CD"
		agstrsql = agstrsql & " and M_店舗.地区CD = M_地区.地区CD"
	end if
'	agstrsql = agstrsql & " where M_店舗 .企業CD = " & agintKigyoCd
	'通常
	IF right(session("ProcId"),1) = "0" THEN
		agstrsql = agstrsql & "   where M_店舗.企業CD = " & agintKigyoCd
		agstrsql = agstrsql & "   and   M_店舗.店舗CD IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	ELSE
		agstrsql = agstrsql & "   where RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		agstrsql = agstrsql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN "
		agstrsql = agstrsql & "       (" & agstrTenpoData & ")"		
	END IF

	agstrsql = agstrsql & " and M_店舗.店舗区分 = 0"
	agstrsql = agstrsql & " order by "
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " M_業態.業態CD"
	else
		agstrsql = agstrsql & " M_地区.地区CD"
	end if
	agstrsql = agstrsql & ",M_店舗.店舗CD"

''Response.Write "<br>" & agstrSQL
''Response.End	
	'検索データの取得
	objConn.EXECUTE agstrsql, xCnt

	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afGetData: " & Err.Description & ": " & agstrsql, "Error", Session("PROCID"))
		Call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		Exit function
	End If

	afGetData = true

end function

sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrSql
	Dim xobjSvf		'帳票エンジン


'	'①データベース接続
'	call cfConnectDatabase
	
	'②レポート表示
	'SVF作成
	'★★★★ここから★★★★★

	'-----ﾜｰｸ抽出SQL
	apstrSql = "SELECT *"
	'apstrSql = apstrSql & ",Right('00000000'+convert(varchar,企業CD),9) As 改ページキー"
	IF right(session("ProcId"),1) = "3" THEN
		apstrSql = apstrSql & ",0 as 改ページキー"
	else
		apstrSql = apstrSql & ",企業CD as 改ページキー"	
	end if
	apstrSql = apstrSql & " FROM SVF_損益計算書店舗別"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	apstrSql = apstrSql & " AND 作成日時 = '" & apstrSysDateTime & "'"
	apstrSql = apstrSql & " ORDER BY case when 企業CD=" & Session("wk_ComCD") & " then 0 else 企業CD end,業態CD,店舗CD"

	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr080.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "総合計出力区分"     , xintNoSelect
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDateTime)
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
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql
Dim apintRecCnt

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'勤怠基本マスタからデータ取得
	agstrSQL = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月 " _
			 & "FROM M_企業 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(agstrSQL,apintRecCnt,agstrShimebi,false)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("決算日が設定されていません")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			call asMsgHTML("決算日が設定されていません")
			exit function
		end if
	end select
	
	'M_在庫ｺﾝﾄﾛｰﾙから単価計算区分を取得
	agstrSQL = "select 単価計算区分 from M_在庫ｺﾝﾄﾛｰﾙ where 企業CD = " & agintKigyoCd 

	select case cfGetSearchData(agstrSql,agintTankaKbn,false)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("在庫基本マスタに必要なデータが存在しませんでした")
		exit function
	case SQL_SUCCESS
		if isnull(agintTankaKbn) = true then
			call asMsgHTML("在庫基本マスタに必要なデータが存在しませんでした")
			exit function
		end if
		agintTankaKbn = cint(agintTankaKbn)
	end select
	
	call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
	
	afGetShimebi = true
		
End function
%>


<%
Sub asMsgHTML(apstrMsg1)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<!--	<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
<%		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()	%>
	<body onload="ajPrevOn()">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
<%
End Sub
%>

