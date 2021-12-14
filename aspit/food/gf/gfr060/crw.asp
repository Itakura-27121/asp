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
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2002/03/14 Ver 001 版数を001とする  by 林田
'*              : 2010/04/13 Rev 10.4.13 SVF化対応、FCE･FCR･SVR対応、ｽﾄｱﾄﾞ廃止　by 大庭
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


//二重クリック防止
function CommandReadrawOK(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";

}

//-->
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

Dim agstrRuiDateF		'累計日付FROM
Dim agstrRuiNenF		'累計年月FROM

Dim agintNoSelect		'店舗選択なし

Const KESSAN_NOSET = 2	'決算日取得ｴﾗｰ
Const WORK_SET_ERR = 3	'ﾜｰｸﾌｧｲﾙ作成ｴﾗｰ

Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分(0:-黒字 1:▲赤字)

Dim agstrProcId
Dim agstrKigyoTbl()

Dim agstrRuiDateT
Dim agstrRuiNenT
Dim agstrZenDateF
Dim agstrZenDateT
Dim agstrZenNen
Dim agstrRuiZenDateF
Dim agstrRuiZenDateT
Dim agstrRuiZenNenF
Dim agstrRuiZenNenT

Dim agstrYokuNen
Dim agstrZenYokuNen

Dim apstrJoinSql
Dim apstrItemKigyoCD_L
Dim apstrItemKigyoNM_L
Dim apstrItemKigyoNM_R
Dim apstrItemTenpoNM

Dim apintSVRSoGokeiFlg
Dim agstrDateF_old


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
Dim xKigyoIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	agstrSysDate = cfSetDatetime()				'ｼｽﾃﾑ日付	
	agstrSessionID = Session.SessionID			'SESSIONID
	agstrProcId = right(trim(SESSION("ProcId")),1)
	apintSVRSoGokeiFlg = 1
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'帳票ﾏｲﾅｽ表示区分取得
	If afGetMinusDisplayKbn() = False Then Exit Sub

	'対象企業取得
	if afGetKigyo() = false then exit sub

	for xKigyoIdx = 0 to ubound(agstrKigyoTbl,2)
		
		agintKigyoCd = agstrKigyoTbl(0,xKigyoIdx)

		'締日取得
		if afGetShimebi() = false then exit sub

		'ﾜｰｸﾃｰﾌﾞﾙ作成（ｽﾄｱﾄﾞより移植）
		if afWorkInsert() = false then exit sub
		
		'SVR時、総合計出力判定
		if agstrProcId = 3 and Instr(request("selTenpo"),"NOSELECT")>0 _
		   and xKigyoIdx > 0 and apintSVRSoGokeiFlg = 1 then 
			
			'科目の一致ﾁｪｯｸ
			select case afKamokuChk(agstrKigyoTbl(0,xKigyoIdx),agstrKigyoTbl(0,xKigyoIdx-1))
			case SQL_NG
				exit sub
			case SQL_DATA_NONE
				apintSVRSoGokeiFlg = 0
			case SQL_SUCCESS
			end select
			
			'出力対象期間の一致ﾁｪｯｸ
			if agstrDateF_old <> agstrDateF then
				apintSVRSoGokeiFlg = 0
			end if
				
		end if
		
		agstrDateF_old = agstrDateF
		
	next
	
	if agstrProcId = 3 and apintSVRSoGokeiFlg = 1 and Instr(request("selTenpo"),"NOSELECT")>0 then
		'SVRで総合計出力対象時、全体の総合計出力
		if afGokeiInsert() = false then exit sub
		
	end if

	'ﾚﾎﾟｰﾄ表示
	call afReportHTML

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
			Call csOutputLogTxt(err.number, "afGetMinusDisplayKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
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
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo()
'*  版数　　　: 001
'*  機能概要　: 対象企業取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xTenpo
Dim xCnt

	afGetKigyo = false 
	
	
	select case agstrProcId
	case "0" '通常版
		redim agstrKigyoTbl(0,0)
		agstrKigyoTbl(0,0)=Session("wk_ComCD")
	
	case else  'FCE / FCR / SVR
	
		if trim(request("selKigyo"))<>"0" and agstrProcId <> "3" then  '企業選択なし
			redim agstrKigyoTbl(0,0)
			agstrKigyoTbl(0,0)=trim(request("selKigyo"))
	
		else                                    '企業選択あり
			xSql = "select distinct M_店舗.企業CD from M_店舗 "
			
			xSql = xSql & "INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ"
			xSql = xSql & "  ON  M_店舗.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "			
'			xSql = xSql & "LEFT JOIN M_店舗詳細"
'			xSql = xSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
'			xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
'			xSql = xSql & "LEFT JOIN M_企業修正"
'			xSql = xSql & "  ON M_店舗.企業CD = M_企業修正.企業CD "			

			if agstrProcId = "3" then 
				xSql = xSql & "INNER JOIN M_SVR担当店舗 "
				xSql = xSql & "  ON  M_店舗.企業CD=M_SVR担当店舗.企業CD "
				xSql = xSql & "  AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD "
			end if
			
'			xSql = xSql & "WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
'			xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'			xSql = xSql & "            ELSE '9999/99/99' END) >= '" & request("hidBaseDate") & "'"				
			xSql = xSql & "WHERE 店舗区分=0 "
			
			select case agstrProcId 
			case "1"   'FCE
				xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & Session("wk_ComCD")
			case "2"   'FCR
				xSql = xSql & " AND (M_店舗.企業CD=" & Session("wk_ComCD") & " or FCｻﾞｰ企業CD=" & Session("wk_ComCD") & ")"
			case "3"   'SVR	
				xSql = xSql & " AND ﾛｸﾞｲﾝ企業CD=" & Session("wk_ComCD")
				xSql = xSql & " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & Session("LogonId") & "'"			
					
			end select
			if Instr(request("selTenpo"),"NOSELECT")=0 then '店舗選択あり
				xSql = xSql & "  and right('0000000'+convert(varchar,M_店舗.企業CD),8)+right('000'+convert(varchar,M_店舗.店舗CD),4) in ("
				xTenpo = split(request("selTenpo"),",")
				for xIdx = 0 to ubound(xTenpo)
					if xIdx <> ubound(xTenpo) then
						xSql = xSql & "'" & trim(xTenpo(xIdx)) & "',"
					else
						xSql = xSql & "'" & trim(xTenpo(xIdx)) & "')"
					end if
				next
			end if
		
			select case cfMkArraySearchData(xSql,xCnt,agstrKigyoTbl,false)
			case SQL_NG
			'エラー
				call asErrorHTML(SQL_NG)
				call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				exit function			
			case SQL_DATA_NONE
			'検索データ無し
				call asErrorHTML(SQL_DATA_NONE)
				exit function			
			case SQL_SUCCESS
			end select
			
		end if
		
	end select


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_TBL", "企業CD", "店舗CD" _
						, apstrJoinSql, apstrItemKigyoCD_L, apstrItemKigyoNM_L, apstrItemKigyoNM_R _
						, apstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If	
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afGetKigyo = true
	
	
end function
%>

<%
function afWorkInsert()
'************************************************************************
'*  関数名　　: function afWorkInsert()
'*  版数　　　: 001
'*  機能概要　: ワーク登録処理（ｽﾄｱﾄﾞより移植）
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim xSql
Dim xTenpoSql
Dim xTempTbl()
Dim xCnt
Dim xTenpo

	afWorkInsert = false
	
	on error resume next
	
	'対象店舗抽出用SQL

	xTenpoSql = "select M_店舗.企業CD,M_店舗.店舗CD from M_店舗 "

'	xTenpoSql = xTenpoSql & "LEFT JOIN M_店舗詳細"
'	xTenpoSql = xTenpoSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
'	xTenpoSql = xTenpoSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
'	xTenpoSql = xTenpoSql & "LEFT JOIN M_企業修正"
'	xTenpoSql = xTenpoSql & "  ON M_店舗.企業CD = M_企業修正.企業CD "
		
	if agstrProcId = "3" then  'SVR
		xTenpoSql = xTenpoSql & "INNER JOIN M_SVR担当店舗 "
		xTenpoSql = xTenpoSql & "  ON  M_店舗.企業CD=M_SVR担当店舗.企業CD "
		xTenpoSql = xTenpoSql & "  AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD "				
	end if
		
'	xTenpoSql = xTenpoSql & "WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
'	xTenpoSql = xTenpoSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xTenpoSql = xTenpoSql & "            ELSE '9999/99/99' END) >= '" & request("hidBaseDate") & "'"				
	xTenpoSql = xTenpoSql & "WHERE M_店舗.企業CD=" & agintKigyoCd
	xTenpoSql = xTenpoSql & "  AND 店舗区分=0"
		
	select case agstrProcId
	case "1"       'FCE
		xTenpoSql = xTenpoSql & "  AND FCｵｰﾅｰ企業CD=" & Session("wk_ComCD")
			
	case "2"       'FCR
		xTenpoSql = xTenpoSql & "  AND (M_店舗.企業CD=" & Session("wk_ComCD") & " or FCｻﾞｰ企業CD=" & Session("wk_ComCD") & ")"
		
	case "3"       'SVR
		xTenpoSql = xTenpoSql & "  AND ﾛｸﾞｲﾝ企業CD=" & Session("wk_ComCD")
		xTenpoSql = xTenpoSql & "  AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & Session("LogonId") & "'"
		
	end select
			
	if Instr(request("selTenpo"),"NOSELECT")=0 then '店舗選択あり
		if agstrProcId = "0" then  '通常版
			xTenpoSql = xTenpoSql & " and M_店舗.店舗CD in (" & request("selTenpo") & ")"

		else                       '通常版以外
			xTenpoSql = xTenpoSql & "  and right('0000000'+convert(varchar,M_店舗.企業CD),8)+right('000'+convert(varchar,M_店舗.店舗CD),4) in ("
			xTenpo = split(request("selTenpo"),",")
			for xIdx = 0 to ubound(xTenpo)
				if xIdx <> ubound(xTenpo) then
					xTenpoSql = xTenpoSql & "'" & trim(xTenpo(xIdx)) & "',"
				else
					xTenpoSql = xTenpoSql & "'" & trim(xTenpo(xIdx)) & "')"
				end if
			next
		end if
	end if			


	'------------------------------------------------------------------------
	' 					売上原価使用ファイル設定                             
	'------------------------------------------------------------------------
	Dim xZaikoNengetu
	Dim xZaikoTanka
	Dim xZaikoTankaNM
	Dim xZaikoFlg      '0：在庫F　1：在庫履歴F
	
	xSql = "SELECT CASE WHEN 締年月 IS NULL THEN '1900/01' ELSE 締年月 END"
	xSql = xSql & ",単価計算区分"
	xSql = xSql & ",CASE WHEN 単価計算区分=0 THEN '当月末最終仕入単価' ELSE '当月末月別総平均単価' END"
	xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & agintKigyoCd

	select case cfMkArraySearchData(xSql,xCnt,xTempTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function			
	case SQL_DATA_NONE
	'検索データ無し→次の企業へ
		afWorkInsert=true
		exit function			
	case SQL_SUCCESS
		xZaikoNengetu=xTempTbl(0,0)
		xZaikoTanka=xTempTbl(1,0)
		xZaikoTankaNM=xTempTbl(2,0)
	end select

	if xZaikoNengetu >= agstrNengetu then
		xZaikoFlg=1  '在庫履歴F使用
	else
		xZaikoFLG=0  '在庫F使用
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆



'------------------------------------------------------------------------
' 					売上高作成				                             
'		処理内容:日別売上ファイル(純売上)・日別予算ファイル(金額)を抽出	 
'------------------------------------------------------------------------

	xSql = "INSERT INTO SVF_損益計算書単月"

	xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,合計CD,合計名称,経費CD,"
	xSql = xSql & " 集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & " 単月前年,単月予算,単月実績,単月前年比,単月予算比,"
	xSql = xSql & " 累計前年,累計予算,累計実績,累計前年比,累計予算比)"

	xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "',"
	xSql = xSql & " M_選択店舗.企業CD,M_選択店舗.店舗CD,'',"'M_選択店舗.店舗名称,
	xSql = xSql & " 1 合計CD,'売上高' 合計名称,0 経費CD,"
	xSql = xSql & " 0 集計科目CD,null 集計科目名称,0 科目CD,null 科目名称,0 行番号1,0 行番号2,"
	xSql = xSql & " ISNULL(前年日別.売上,0),"
	xSql = xSql & " ISNULL(日別予算.売上,0),"
	xSql = xSql & " ISNULL(日別売上.売上,0),"
	xSql = xSql & " CASE WHEN ISNULL(日別売上.売上,0)=0 OR ISNULL(前年日別.売上,0)=0 THEN 0 "
	xSql = xSql & "      ELSE ISNULL(日別売上.売上,0)/ISNULL(前年日別.売上,0)*100 END,"
	xSql = xSql & " CASE WHEN ISNULL(日別売上.売上,0)=0 OR ISNULL(日別予算.売上,0)=0 THEN 0 "
	xSql = xSql & "      ELSE ISNULL(日別売上.売上,0)/ISNULL(日別予算.売上,0)*100 END,"
	xSql = xSql & " ISNULL(前年日別累計.売上,0),"
	xSql = xSql & " ISNULL(日別予算累計.売上,0),"
	xSql = xSql & " ISNULL(日別売上累計.売上,0),"
	xSql = xSql & " CASE WHEN ISNULL(日別売上累計.売上,0)=0 OR ISNULL(前年日別累計.売上,0)=0 THEN 0 "
	xSql = xSql & "     ELSE ISNULL(日別売上累計.売上,0)/ISNULL(前年日別累計.売上,0)*100 END,"
	xSql = xSql & " CASE WHEN ISNULL(日別売上累計.売上,0)=0 OR ISNULL(日別予算累計.売上,0)=0 THEN 0 "
	xSql = xSql & "     ELSE ISNULL(日別売上累計.売上,0)/ISNULL(日別予算累計.売上,0)*100 END"
	
	xSql = xSql & " FROM (" & xTenpoSql & ") as M_選択店舗"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(純売上) AS 売上"
	xSql = xSql & " 	FROM A_日別売上F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrRuiDateF & "' AND '" & agstrRuiDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 日別売上累計"
	xSql = xSql & " ON M_選択店舗.企業CD=日別売上累計.企業CD AND M_選択店舗.店舗CD=日別売上累計.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(金額) AS 売上"
	xSql = xSql & " 	FROM A_日別売上予算F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrRuiDateF & "' AND '" & agstrRuiDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 日別予算累計"
	xSql = xSql & " ON M_選択店舗.企業CD=日別予算累計.企業CD AND M_選択店舗.店舗CD=日別予算累計.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(純売上) AS 売上"
	xSql = xSql & " 	FROM A_日別売上F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrRuiZenDateF & "' AND '" & agstrRuiZenDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 前年日別累計"
	xSql = xSql & " ON M_選択店舗.企業CD=前年日別累計.企業CD AND M_選択店舗.店舗CD=前年日別累計.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(純売上) AS 売上"
	xSql = xSql & " 	FROM A_日別売上F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 日別売上"
	xSql = xSql & " ON M_選択店舗.企業CD=日別売上.企業CD AND M_選択店舗.店舗CD=日別売上.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(金額) AS 売上"
	xSql = xSql & " 	FROM A_日別売上予算F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 日別予算"
	xSql = xSql & " ON M_選択店舗.企業CD=日別予算.企業CD AND M_選択店舗.店舗CD=日別予算.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT 企業CD,店舗CD,SUM(純売上) AS 売上"
	xSql = xSql & " 	FROM A_日別売上F"
	xSql = xSql & " 	WHERE 売上日 BETWEEN '" & agstrZenDateF & "' AND '" & agstrZenDateT & "'"
	xSql = xSql & " 	GROUP BY 企業CD,店舗CD) 前年日別"
	xSql = xSql & " ON M_選択店舗.企業CD=前年日別.企業CD AND M_選択店舗.店舗CD=前年日別.店舗CD"

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆



'------------------------------------------------------------------------------------
' 					売上原価作成									
'		処理内容:経費予算ファイル(予算)・									
'				在庫コントロールファイルより締年月を判定し、在庫ファイルまたは			
'				在庫履歴ファイルより(金額)を抽出							
'------------------------------------------------------------------------------------

	xSql ="INSERT INTO SVF_損益計算書単月"
	xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
	xSql = xSql & " 合計CD,合計名称,経費CD,集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & " 単月前年,単月予算,単月実績,単月前年比,単月予算比)"

	xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "',"
	xSql = xSql & " M_選択店舗.企業CD,M_選択店舗.店舗CD,'',"
	xSql = xSql & " 2 合計CD,'売上原価' 合計名称,0 経費CD,"
	xSql = xSql & " 0 集計科目CD,null 集計科目名称,0 科目CD,null 科目名称,0 行番号1,0 行番号2, "
	xSql = xSql & " ISNULL(在庫前年.原価,0),"
	xSql = xSql & " ISNULL(経費予算.経費,0),"
	xSql = xSql & " ISNULL(在庫当年.原価,0),"
	xSql = xSql & " CASE WHEN ISNULL(在庫当年.原価,0)=0 OR ISNULL(在庫前年.原価,0)=0 THEN 0 "
	xSql = xSql & "      ELSE ISNULL(在庫当年.原価,0)/ISNULL(在庫前年.原価,0)*100 END,"
	xSql = xSql & " CASE WHEN ISNULL(在庫当年.原価,0)=0 OR ISNULL(経費予算.経費,0)=0 THEN 0 "
	xSql = xSql & "      ELSE ISNULL(在庫当年.原価,0)/ISNULL(経費予算.経費,0)*100 END "
	
	xSql = xSql & " FROM (" & xTenpoSql & ") as M_選択店舗"

	'在庫ファイル当月分
	IF xZaikoFLG=0 then

		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " (SELECT G_在庫F.企業CD,G_在庫F.店舗CD,"
		xSql = xSql & "  SUM("
		xSql = xSql & "		(CASE WHEN 年月='" & agstrNengetu & "' THEN 当月移動出庫金額"
		xSql = xSql & "			  WHEN 年月='" & agstrYokuNen & "' THEN 翌月移動出庫金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月売上出庫金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月売上出庫金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月入力出庫金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月入力出庫金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月ﾒﾆｭｰ廃棄金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月ﾒﾆｭｰ廃棄金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月食材廃棄金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月食材廃棄金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月棚卸出庫金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月棚卸出庫金額"
		xSql = xSql & "		      ELSE 0 END)"
		xSql = xSql & "	   -(CASE WHEN 年月='" & agstrNengetu & "' THEN 当月本部移動入庫金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月本部移動入庫金額"
		xSql = xSql & "		      ELSE 0 END"
		xSql = xSql & "		+CASE WHEN 年月='" & agstrNengetu & "' THEN 当月移動入庫金額"
		xSql = xSql & "		      WHEN 年月='" & agstrYokuNen & "' THEN 翌月移動入庫金額"
		xSql = xSql & "		      ELSE 0 END)"
		xSql = xSql & "		) AS 原価"
		
		xSql = xSql & "	  FROM ((G_在庫F "
		xSql = xSql & "	  LEFT JOIN M_企業食材 ON "
		xSql = xSql & "	    (G_在庫F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫F.企業CD = M_企業食材.企業CD)) "
		xSql = xSql & "	  LEFT JOIN M_大分類 ON "
		xSql = xSql & "	    (M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
		xSql = xSql & "	  LEFT JOIN M_科目 ON "
		xSql = xSql & "	    (M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
		xSql = xSql & "	  WHERE M_科目.経費区分<>1"
		xSql = xSql & "	  GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD"
		xSql = xSql & "	) 在庫当年"
		xSql = xSql & "	ON M_選択店舗.企業CD=在庫当年.企業CD AND M_選択店舗.店舗CD=在庫当年.店舗CD"

		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	(SELECT G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,"
		xSql = xSql & "		SUM(((当月移動出庫数+当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
		xSql = xSql & "			-(当月本部移動入庫数+当月移動入庫数))* " & xZaikoTankaNM & ") AS 原価"
		
		xSql = xSql & "	  FROM ((G_在庫履歴F "
		xSql = xSql & "	  LEFT JOIN M_企業食材 ON "
		xSql = xSql & "	    (G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫履歴F.企業CD = M_企業食材.企業CD)) "
		xSql = xSql & "	  LEFT JOIN M_大分類 ON "
		xSql = xSql & "	    (M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
		xSql = xSql & "	  LEFT JOIN M_科目 ON "
		xSql = xSql & "	    (M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
		xSql = xSql & "	  WHERE 年月='" & agstrZenNen & "' AND M_科目.経費区分<>1"
		xSql = xSql & "	  GROUP BY G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,年月"
		xSql = xSql & "	) 在庫前年"
		xSql = xSql & "	ON M_選択店舗.企業CD=在庫前年.企業CD AND M_選択店舗.店舗CD=在庫前年.店舗CD "


	'在庫履歴ファイル
	ELSE
		
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,"
		xSql = xSql & "   SUM(((当月移動出庫数+当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
		xSql = xSql & "       -(当月本部移動入庫数+当月移動入庫数))*" & xZaikoTankaNM & ") AS 原価"
		xSql = xSql & "   FROM ((G_在庫履歴F "
		xSql = xSql & "   LEFT JOIN M_企業食材 ON "
		xSql = xSql & "     (G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫履歴F.企業CD = M_企業食材.企業CD))" 
		xSql = xSql & "   LEFT JOIN M_大分類 ON "
		xSql = xSql & "     (M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
		xSql = xSql & "   LEFT JOIN M_科目 ON "
		xSql = xSql & "     (M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
		xSql = xSql & "   WHERE 年月='" & agstrNengetu & "' AND M_科目.経費区分<>1"
		xSql = xSql & "   GROUP BY G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,年月"
		xSql = xSql & "	) 在庫当年"
		xSql = xSql & " ON M_選択店舗.企業CD=在庫当年.企業CD AND M_選択店舗.店舗CD=在庫当年.店舗CD"
	
		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	(SELECT G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,"
		xSql = xSql & "	  SUM(((当月移動出庫数+当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
		xSql = xSql & "	      -(当月本部移動入庫数+当月移動入庫数))*" & xZaikoTankaNM & ") AS 原価"
		xSql = xSql & "	  FROM ((G_在庫履歴F "
		xSql = xSql & "	  LEFT JOIN M_企業食材 ON "
		xSql = xSql & "	    (G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫履歴F.企業CD = M_企業食材.企業CD))"
		xSql = xSql & "	  LEFT JOIN M_大分類 ON "
		xSql = xSql & "	    (M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD))" 
		xSql = xSql & "	  LEFT JOIN M_科目 ON "
		xSql = xSql & "	    (M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
		xSql = xSql & "	  WHERE 年月='" & agstrZenNen & "' AND M_科目.経費区分<>1"
		xSql = xSql & "	  GROUP BY G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,年月"
		xSql = xSql & "	) 在庫前年"
		xSql = xSql & "	ON M_選択店舗.企業CD=在庫前年.企業CD AND M_選択店舗.店舗CD=在庫前年.店舗CD "
	
	end if

	xSql = xSql & "	LEFT JOIN"
	xSql = xSql & "	  (SELECT M_科目.企業CD, F_経費予算F.店舗CD,SUM(F_経費予算F.予算金額) AS 経費"
	xSql = xSql & "	   FROM M_科目 INNER JOIN F_経費予算F"
	xSql = xSql & "	   ON (M_科目.企業CD = F_経費予算F.企業CD) AND (M_科目.科目CD = F_経費予算F.科目CD)"
	xSql = xSql & "	   WHERE F_経費予算F.年月='" & agstrNengetu & "'"
	xSql = xSql & "	   AND M_科目.経費区分<>1"
	xSql = xSql & "	   GROUP BY M_科目.企業CD,F_経費予算F.店舗CD,F_経費予算F.年月"
	xSql = xSql & "	) 経費予算"
	xSql = xSql & "	ON M_選択店舗.企業CD=経費予算.企業CD AND M_選択店舗.店舗CD=経費予算.店舗CD"

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	
'------------------------------------------------------------------------------------
' 					売上原価作成									
'		処理内容:経費予算ファイル(予算)・									
'				在庫コントロールファイルより締年月を判定し、在庫ファイルまたは			
'				在庫履歴ファイルより(金額)を抽出 【累計実績編】					
'------------------------------------------------------------------------------------

	xSql = "UPDATE SVF_損益計算書単月"
	xSql = xSql & "	SET 累計実績=ISNULL(在庫累計当年.原価,0)"

	xSql = xSql & "	FROM SVF_損益計算書単月 "

	xSql = xSql & "	LEFT JOIN  (" & xTenpoSql & ") as M_選択店舗"
	xSql = xSql & "	  ON SVF_損益計算書単月.企業CD=M_選択店舗.企業CD AND SVF_損益計算書単月.店舗CD=M_選択店舗.店舗CD"

	'在庫履歴ファイル+在庫ファイル当月分+在庫ファイル翌月分(在庫ファイルの年月<=対象年月-1月のとき)

	xSql = xSql & "	LEFT JOIN"
	xSql = xSql & "		("
	xSql = xSql & "		SELECT 在庫.企業CD,在庫.店舗CD,"
	xSql = xSql & "		ISNULL(履歴.原価,0)+ISNULL(在庫.原価,0)+ISNULL(翌月在庫.原価,0) AS 原価"
	xSql = xSql & "		FROM "
	xSql = xSql & "		("
	xSql = xSql & "		SELECT G_在庫F.企業CD,G_在庫F.店舗CD,"
	xSql = xSql & "			SUM((CASE WHEN 年月='" & agstrNengetu & "' THEN 当月移動出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月移動出庫金額"
	xSql = xSql & "	                  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月売上出庫金額"
	xSql = xSql & "	 			      WHEN 年月='" & agstrYokuNen & "' THEN 翌月売上出庫金額"
	xSql = xSql & "	                  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月入力出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月入力出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月食材廃棄金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月食材廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月棚卸出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月棚卸出庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "	           -(CASE WHEN 年月='" & agstrNengetu & "' THEN 当月本部移動入庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrYokuNen & "' THEN 翌月本部移動入庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrNengetu & "' THEN 当月移動入庫金額"
	xSql = xSql & "	   				  WHEN 年月='" & agstrYokuNen & "' THEN 翌月移動入庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "			   ) AS 原価"
	xSql = xSql & "		FROM ((G_在庫F "
	xSql = xSql & "		LEFT JOIN M_企業食材 ON "
	xSql = xSql & "		(G_在庫F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "		LEFT JOIN M_大分類 ON "
	xSql = xSql & "		(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "		LEFT JOIN M_科目 ON "
	xSql = xSql & "		(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "		WHERE M_科目.経費区分<>1"
	xSql = xSql & "		GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD"
	xSql = xSql & "		) 在庫 "
	
	xSql = xSql & "		LEFT JOIN"
	xSql = xSql & "			("
	xSql = xSql & "			SELECT G_在庫F.企業CD,G_在庫F.店舗CD,"
	xSql = xSql & "				SUM((CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月移動出庫金額"
	xSql = xSql & "						  ELSE 0 END"
	xSql = xSql & "					+CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月売上出庫金額"
	xSql = xSql & "	 					  ELSE 0 END"
	xSql = xSql & "	                +CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月入力出庫金額"
	xSql = xSql & "					      ELSE 0 END"
	xSql = xSql & "	                +CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					      ELSE 0 END"
	xSql = xSql & "	                +CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月食材廃棄金額"
	xSql = xSql & "						  ELSE 0 END"
	xSql = xSql & "					+CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月棚卸出庫金額"
	xSql = xSql & "						  ELSE 0 END)"
	xSql = xSql & "				   -(CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月本部移動入庫金額"
	xSql = xSql & "						  ELSE 0 END"
	xSql = xSql & "					+CASE WHEN 年月<='" & agstrYokuNen & "' THEN 当月移動入庫金額"
	xSql = xSql & "						  ELSE 0 END)"
	xSql = xSql & "			       ) AS 原価"
	xSql = xSql & "			FROM ((G_在庫F "
	xSql = xSql & "			LEFT JOIN M_企業食材 ON "
	xSql = xSql & "			(G_在庫F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "			LEFT JOIN M_大分類 ON "
	xSql = xSql & "			(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "			LEFT JOIN M_科目 ON "
	xSql = xSql & "			(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "			WHERE M_科目.経費区分<>1"
	xSql = xSql & "			GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD"
	xSql = xSql & "			) 翌月在庫 "
	xSql = xSql & "			ON (在庫.店舗CD=翌月在庫.店舗CD) AND"
	xSql = xSql & "			 (在庫.企業CD = 翌月在庫.企業CD)"
	
	xSql = xSql & "			LEFT JOIN"
	xSql = xSql & "			("
	xSql = xSql & "				SELECT G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,"
	xSql = xSql & "					SUM(((当月移動出庫数+当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
	xSql = xSql & "	                    -(当月本部移動入庫数+ 当月移動入庫数))*" & xZaikoTankaNM & ") AS 原価"
	xSql = xSql & "				FROM ((G_在庫履歴F "
	xSql = xSql & "				LEFT JOIN M_企業食材 ON "
	xSql = xSql & "				(G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫履歴F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "				LEFT JOIN M_大分類 ON "
	xSql = xSql & "				(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "				LEFT JOIN M_科目 ON "
	xSql = xSql & "				(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "				WHERE (年月 BETWEEN '" & agstrRuiNenF& "' AND '" & agstrRuiNenT& "') AND M_科目.経費区分<>1"
	xSql = xSql & "				GROUP BY G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD"
	xSql = xSql & "			) 履歴 "
	xSql = xSql & "			ON (在庫.店舗CD=履歴.店舗CD) AND"
	xSql = xSql & "			 (在庫.企業CD = 履歴.企業CD)"
	xSql = xSql & "	) 在庫累計当年"
	xSql = xSql & "	ON SVF_損益計算書単月.企業CD=在庫累計当年.企業CD AND SVF_損益計算書単月.店舗CD=在庫累計当年.店舗CD"

	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 合計CD=2"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆



'------------------------------------------------------------------------------------
' 					売上原価作成									
'		処理内容:経費予算ファイル(予算)・									
'				在庫コントロールファイルより締年月を判定し、在庫ファイルまたは			
'				在庫履歴ファイルより(金額)を抽出 【前年累計編】					
'------------------------------------------------------------------------------------


	xSql = "UPDATE SVF_損益計算書単月"
	xSql = xSql & "	SET "
	xSql = xSql & "	累計前年=ISNULL(在庫累計前年.原価,0),"
	xSql = xSql & "	累計前年比=	CASE WHEN ISNULL(SVF_損益計算書単月.累計実績,0)=0 OR ISNULL(在庫累計前年.原価,0)=0"
	xSql = xSql & "	                 THEN 0 "
	xSql = xSql & "				     ELSE ISNULL(SVF_損益計算書単月.累計実績,0)/ISNULL(在庫累計前年.原価,0)*100 END"

	xSql = xSql & "	FROM SVF_損益計算書単月 "
	
	xSql = xSql & "	LEFT JOIN  (" & xTenpoSql & ") as M_選択店舗"
	xSql = xSql & "	  ON SVF_損益計算書単月.企業CD=M_選択店舗.企業CD AND SVF_損益計算書単月.店舗CD=M_選択店舗.店舗CD "

	'在庫履歴ファイル+在庫ファイル当月分+在庫ファイル翌月分(在庫ファイルの年月<=対象年月-1月のとき)

	xSql = xSql & "	LEFT JOIN"
	xSql = xSql & "	("
	xSql = xSql & "		SELECT 在庫.企業CD,在庫.店舗CD,"
	xSql = xSql & "		履歴.原価+在庫.原価 AS 原価"
	xSql = xSql & "		FROM "
	xSql = xSql & "		("
	xSql = xSql & "		SELECT G_在庫F.企業CD,G_在庫F.店舗CD,"
	xSql = xSql & "			SUM((CASE WHEN 年月='" & agstrZenNen & "' THEN 当月移動出庫金額"
	xSql = xSql & "				   	  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月移動出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrZenNen & "' THEN 当月売上出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月売上出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "				+CASE WHEN 年月='" & agstrZenNen & "' THEN 当月入力出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月入力出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrZenNen & "' THEN 当月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "             +CASE WHEN 年月='" & agstrZenNen & "' THEN 当月食材廃棄金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月食材廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrZenNen & "' THEN 当月棚卸出庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月棚卸出庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "   	      - (CASE WHEN 年月='" & agstrZenNen & "' THEN 当月本部移動入庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月本部移動入庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月='" & agstrZenNen & "' THEN 当月移動入庫金額"
	xSql = xSql & "					  WHEN 年月='" & agstrZenYokuNen & "' THEN 翌月移動入庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "			) AS 原価"
	xSql = xSql & "		FROM ((G_在庫F "
	xSql = xSql & "		LEFT JOIN M_企業食材 ON "
	xSql = xSql & "		(G_在庫F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "		LEFT JOIN M_大分類 ON "
	xSql = xSql & "		(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "		LEFT JOIN M_科目 ON "
	xSql = xSql & "		(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "		WHERE M_科目.経費区分<>1"
	xSql = xSql & "		GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD"
	xSql = xSql & "		) 在庫 "
	
	xSql = xSql & "		LEFT JOIN"
	xSql = xSql & "		("
	xSql = xSql & "		SELECT G_在庫F.企業CD,G_在庫F.店舗CD,"
	xSql = xSql & "			SUM((CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月移動出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "				+CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月売上出庫金額"
	xSql = xSql & "				      ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月入力出庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月ﾒﾆｭｰ廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "				+CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月食材廃棄金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月棚卸出庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "	          - (CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月本部移動入庫金額"
	xSql = xSql & "					  ELSE 0 END"
	xSql = xSql & "	            +CASE WHEN 年月<='" & agstrZenYokuNen & "' THEN 当月移動入庫金額"
	xSql = xSql & "					  ELSE 0 END)"
	xSql = xSql & "			) AS 原価"
	xSql = xSql & "		FROM ((G_在庫F "
	xSql = xSql & "		LEFT JOIN M_企業食材 ON "
	xSql = xSql & "		(G_在庫F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "		LEFT JOIN M_大分類 ON "
	xSql = xSql & "		(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "		LEFT JOIN M_科目 ON "
	xSql = xSql & "		(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "		WHERE M_科目.経費区分<>1"
	xSql = xSql & "		GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD"
	xSql = xSql & "		) 翌月在庫 "
	xSql = xSql & "		ON (在庫.店舗CD=翌月在庫.店舗CD) AND"
	xSql = xSql & "		 (在庫.企業CD = 翌月在庫.企業CD)"
	
	xSql = xSql & "		LEFT JOIN"
	xSql = xSql & "		("
	xSql = xSql & "			SELECT G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD,"
	xSql = xSql & "				SUM(((当月移動出庫数+当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
	xSql = xSql & "	                -(当月本部移動入庫数+当月移動入庫数))*" & xZaikoTankaNM & ") AS 原価"
	xSql = xSql & "			FROM ((G_在庫履歴F "
	xSql = xSql & "			LEFT JOIN M_企業食材 ON "
	xSql = xSql & "			(G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD) AND (G_在庫履歴F.企業CD = M_企業食材.企業CD)) "
	xSql = xSql & "			LEFT JOIN M_大分類 ON "
	xSql = xSql & "			(M_企業食材.企業CD = M_大分類.企業CD) AND (M_企業食材.大分類CD = M_大分類.大分類CD)) "
	xSql = xSql & "			LEFT JOIN M_科目 ON "
	xSql = xSql & "			(M_大分類.科目CD = M_科目.科目CD) AND (M_大分類.企業CD = M_科目.企業CD)"
	xSql = xSql & "			WHERE (年月 BETWEEN '" & agstrRuiZenNenF & "' AND '" & agstrRuiZenNenT & "') AND  M_科目.経費区分<>1"
	xSql = xSql & "			GROUP BY G_在庫履歴F.企業CD,G_在庫履歴F.店舗CD"
	xSql = xSql & "		) 履歴 "
	xSql = xSql & "		ON (在庫.店舗CD=履歴.店舗CD) AND"
	xSql = xSql & "		 (在庫.企業CD = 履歴.企業CD)"
	xSql = xSql & "	) 在庫累計前年"
	xSql = xSql & "	ON SVF_損益計算書単月.企業CD=在庫累計前年.企業CD AND SVF_損益計算書単月.店舗CD=在庫累計前年.店舗CD"

	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 合計CD=2"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd


	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'------------------------------------------------------------------------------------
' 					売上原価作成									
'		処理内容:経費予算ファイル(予算)・									
'				在庫コントロールファイルより締年月を判定し、在庫ファイルまたは			
'			在庫履歴ファイルより(金額)を抽出 【累計予算編】
'------------------------------------------------------------------------------------

	xSql = " UPDATE SVF_損益計算書単月"
	xSql = xSql & " SET "
	xSql = xSql & " 累計予算=ISNULL(経費予算累計.経費,0),"
	xSql = xSql & " 累計予算比=CASE WHEN ISNULL(SVF_損益計算書単月.累計実績,0)=0 OR ISNULL(経費予算累計.経費,0)=0 "
	xSql = xSql & "                 THEN 0 "
	xSql = xSql & " 		        ELSE ISNULL(SVF_損益計算書単月.累計実績,0)/ISNULL(経費予算累計.経費,0)*100 END"

	xSql = xSql & " FROM SVF_損益計算書単月 "
	
	xSql = xSql & "	LEFT JOIN  (" & xTenpoSql & ") as M_選択店舗"
	xSql = xSql & "	  ON SVF_損益計算書単月.企業CD=M_選択店舗.企業CD AND SVF_損益計算書単月.店舗CD=M_選択店舗.店舗CD"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " 	(SELECT M_科目.企業CD, F_経費予算F.店舗CD,SUM(F_経費予算F.予算金額) AS 経費"
	xSql = xSql & " 	FROM M_科目 INNER JOIN F_経費予算F"
	xSql = xSql & " 	ON (M_科目.企業CD = F_経費予算F.企業CD) AND (M_科目.科目CD = F_経費予算F.科目CD)"
	xSql = xSql & " 	WHERE F_経費予算F.年月 BETWEEN '" & agstrRuiNenF & "' AND '" & agstrRuiNenT & "'"
	xSql = xSql & " 	AND M_科目.経費区分<>1"
	xSql = xSql & " 	GROUP BY M_科目.企業CD,F_経費予算F.店舗CD) 経費予算累計"
	xSql = xSql & " ON SVF_損益計算書単月.企業CD=経費予算累計.企業CD AND SVF_損益計算書単月.店舗CD=経費予算累計.店舗CD "
	
	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 合計CD=2"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if
	
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	

'------------------------------------------------------------------------
' 					売上総利益作成			                              
'------------------------------------------------------------------------

	xSql = "INSERT INTO SVF_損益計算書単月"

	xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,合計CD,合計名称,経費CD,"
	xSql = xSql & "  集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & "  単月前年,単月予算,単月実績,単月前年比,単月予算比,"
	xSql = xSql & "  累計前年,累計予算,累計実績,累計前年比,累計予算比)"

	xSql = xSql & " SELECT 売上高.SESSIONID,"
	xSql = xSql & " 	売上高.作成日時,"
	xSql = xSql & " 	売上高.企業CD,"
	xSql = xSql & " 	売上高.店舗CD,'',"'売上高.店舗名称,
	xSql = xSql & " 	3 合計CD,'売上総利益' 合計名称,0 経費CD,"
	xSql = xSql & " 	0 集計科目CD,null 集計科目名称,0 科目CD,null 科目名称,0 行番号1,0 行番号2,"
	xSql = xSql & " 	売上高.単月前年-売上原価.単月前年,"
	xSql = xSql & " 	売上高.単月予算-売上原価.単月予算,"
	xSql = xSql & " 	売上高.単月実績-売上原価.単月実績,"

	xSql = xSql & " 	CASE WHEN (売上高.単月実績-売上原価.単月実績)=0 OR (売上高.単月前年-売上原価.単月前年)=0 THEN 0" 
	xSql = xSql & " 		ELSE (売上高.単月実績-売上原価.単月実績)/(売上高.単月前年-売上原価.単月前年)*100 END,"

	xSql = xSql & " 	CASE WHEN (売上高.単月実績-売上原価.単月実績)=0 OR (売上高.単月予算-売上原価.単月予算)=0 THEN 0 "
	xSql = xSql & " 		ELSE (売上高.単月実績-売上原価.単月実績)/(売上高.単月予算-売上原価.単月予算)*100 END,"

	xSql = xSql & " 	売上高.累計前年-売上原価.累計前年,"
	xSql = xSql & " 	売上高.累計予算-売上原価.累計予算,"
	xSql = xSql & " 	売上高.累計実績-売上原価.累計実績,"

	xSql = xSql & " 	CASE WHEN (売上高.累計実績-売上原価.累計実績)=0 OR (売上高.累計前年-売上原価.累計前年)=0 THEN 0" 
	xSql = xSql & " 		ELSE (売上高.累計実績-売上原価.累計実績)/(売上高.累計前年-売上原価.累計前年)*100 END,"

	xSql = xSql & " 	CASE WHEN (売上高.累計実績-売上原価.累計実績)=0 OR (売上高.累計予算-売上原価.累計予算)=0 THEN 0 "
	xSql = xSql & " 		ELSE (売上高.累計実績-売上原価.累計実績)/(売上高.累計予算-売上原価.累計予算)*100 END"

	xSql = xSql & " 	FROM "
	xSql = xSql & " 	(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=1) 売上高 "
	xSql = xSql & "     INNER JOIN "
	xSql = xSql & " 	(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=2) 売上原価 ON "
	xSql = xSql & " 	(売上高.SESSIONID = 売上原価.SESSIONID) AND"
	xSql = xSql & " 	(売上高.作成日時 = 売上原価.作成日時) AND"
	xSql = xSql & " 	(売上高.企業CD = 売上原価.企業CD) AND"
	xSql = xSql & " 	(売上高.店舗CD = 売上原価.店舗CD)"
	
	xSql = xSql & " WHERE (売上高.SESSIONID='" & agstrSessionID & "')"
	xSql = xSql & "   AND (売上高.作成日時='" & agstrSysDate & "')"
	xSql = xSql & "   AND (売上高.企業CD=" & agintKigyoCd & ")"

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if


'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'------------------------------------------------------------------------
' 			科目の基本行作成	                              
'------------------------------------------------------------------------
Dim xIdx
Dim xGyoNo
Dim xKamokuTbl()
Dim xKamokuCnt

	'[集計科目] + [集計科目に紐づかない科目] を抽出
	xSql = "SELECT 科目CD, 集計区分, 科目名称"
	xSql = xSql & " FROM M_科目"
	xSql = xSql & " WHERE 企業CD=" & agintKigyoCd 
	xSql = xSql & "   AND 集計科目CD=0"
	xSql = xSql & "   AND 経費区分=1"
	xSql = xSql & " ORDER BY 行番号,科目CD"


	select case cfMkArraySearchData(xSql,xKamokuCnt,xKamokuTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function			
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_SUCCESS
	end select
		
	'行番号を振りながら登録
	xGyoNo = 0
	for xIdx = 0 to xKamokuCnt-1
			
		if cint(xKamokuTbl(1,xIdx))=1 then '集計科目の場合、紐づく下位の科目を登録
		
			xSql = "INSERT INTO SVF_損益計算書単月"

			xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
			xSql = xSql & "  合計CD,合計名称,経費CD,"
			xSql = xSql & "  集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2)"

			xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "',"
			xSql = xSql & " 	M_選択店舗.企業CD,M_選択店舗.店舗CD,'',"
			xSql = xSql & " 	4 合計CD,null 合計名称,0 経費CD,"
			xSql = xSql & " 	" & xKamokuTbl(0,xIdx) & " 集計科目CD,'" & xKamokuTbl(2,xIdx) & "' 集計科目名称,"
			xSql = xSql & " 	M_科目.科目CD,M_科目.科目名称,"
			xSql = xSql & " 	" & xGyoNo & " 行番号1,M_科目.行番号 行番号2"
			xSql = xSql & " 	FROM (" & xTenpoSql & ") as M_選択店舗"
			xSql = xSql & " 	INNER JOIN M_科目"
			xSql = xSql & " 	  ON  M_選択店舗.企業CD=M_科目.企業CD"
			xSql = xSql & " 	  AND M_科目.集計科目CD=" & xKamokuTbl(0,xIdx)
			xSql = xSql & " 	  AND M_科目.経費区分=1"

			'SQL実行
			objConn.EXECUTE xSql
	
			If err <> 0 Then
				call asErrorHTML(SQL_NG)
				call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				exit function	
			end if
			
			xGyoNo = xGyoNo + 1
					
		end if
		
		xSql = "INSERT INTO SVF_損益計算書単月"

		xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
		xSql = xSql & "  合計CD,合計名称,経費CD,"
		xSql = xSql & "  集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2)"

		xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "',"
		xSql = xSql & " 	M_選択店舗.企業CD,M_選択店舗.店舗CD,'',"
		xSql = xSql & " 	4 合計CD,null 合計名称,1 経費CD,"
		xSql = xSql & " 	" & xKamokuTbl(0,xIdx) & " 集計科目CD,'" & xKamokuTbl(2,xIdx) & "' 集計科目名称,"
		xSql = xSql & " 	0 科目CD,null 科目名称,"
		xSql = xSql & " 	" & xGyoNo & " 行番号1,0 行番号2"
		xSql = xSql & " 	FROM (" & xTenpoSql & ") as M_選択店舗"

		'SQL実行
		objConn.EXECUTE xSql
	
		If err <> 0 Then
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			exit function	
		end if
		
		xGyoNo = xGyoNo + 1
		
	next


'------------------------------------------------------------------------
' 					科目明細部作成			                              	
'------------------------------------------------------------------------

	xSql = "UPDATE SVF_損益計算書単月"
	xSql = xSql & " SET "
	xSql = xSql & " 単月前年=ISNULL(科目前年.実績合計,0),"
	xSql = xSql & " 単月予算=ISNULL(科目予算.実績合計,0),"
	xSql = xSql & " 単月実績=ISNULL(科目実績.実績合計,0),"
	xSql = xSql & " 単月前年比=CASE WHEN ISNULL(科目実績.実績合計,0)=0 OR ISNULL(科目前年.実績合計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(科目実績.実績合計,0)/ISNULL(科目前年.実績合計,0)*100 END,"
	xSql = xSql & " 単月予算比=CASE WHEN ISNULL(科目実績.実績合計,0)=0 OR ISNULL(科目予算.実績合計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(科目実績.実績合計,0)/ISNULL(科目予算.実績合計,0)*100 END,"
	xSql = xSql & " 累計前年=ISNULL(累計前年.実績合計,0),"
	xSql = xSql & " 累計予算=ISNULL(累計予算.実績合計,0),"
	xSql = xSql & " 累計実績=ISNULL(累計実績.実績合計,0),"
	xSql = xSql & " 累計前年比=CASE WHEN ISNULL(累計実績.実績合計,0)=0 OR ISNULL(累計前年.実績合計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(累計実績.実績合計,0)/ISNULL(累計前年.実績合計,0)*100 END,"
	xSql = xSql & " 累計予算比=CASE WHEN ISNULL(累計実績.実績合計,0)=0 OR ISNULL(累計予算.実績合計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(累計実績.実績合計,0)/ISNULL(累計予算.実績合計,0)*100 END"

	xSql = xSql & " FROM SVF_損益計算書単月 "

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD, "
	xSql = xSql & " 	 SUM(F_経費実績F.実績金額) AS 実績合計"
	xSql = xSql & " 	 FROM F_経費実績F"
	xSql = xSql & " 	 WHERE F_経費実績F.年月日 BETWEEN '" & agstrZenDateF & "' AND '" & agstrZenDateT & "'"
	xSql = xSql & " 	 GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD) 科目前年"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       科目前年.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 科目前年.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 科目前年.企業CD)" 

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費予算F.企業CD, F_経費予算F.店舗CD, F_経費予算F.科目CD," 
	xSql = xSql & " 	 F_経費予算F.予算金額 AS 実績合計"
	xSql = xSql & " 	 FROM F_経費予算F"
	xSql = xSql & " 	 WHERE F_経費予算F.年月='" & agstrNengetu & "') 科目予算"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       科目予算.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 科目予算.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 科目予算.企業CD) "

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD, "
	xSql = xSql & " 	 SUM(F_経費実績F.実績金額) AS 実績合計"
	xSql = xSql & " 	 FROM F_経費実績F"
	xSql = xSql & " 	 WHERE F_経費実績F.年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	xSql = xSql & " 	 GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD) 科目実績"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       科目実績.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 科目実績.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 科目実績.企業CD) "

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD, "
	xSql = xSql & " 	 SUM(F_経費実績F.実績金額) AS 実績合計"
	xSql = xSql & " 	 FROM F_経費実績F"
	xSql = xSql & " 	 WHERE F_経費実績F.年月日 BETWEEN '"& agstrRuiZenDateF & "' AND '"& agstrRuiZenDateT & "'"
	xSql = xSql & " 	 GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD) 累計前年"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       累計前年.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 累計前年.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 累計前年.企業CD) "

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費予算F.企業CD, F_経費予算F.店舗CD, F_経費予算F.科目CD, "
	xSql = xSql & " 	 SUM(F_経費予算F.予算金額) AS 実績合計"
	xSql = xSql & " 	 FROM F_経費予算F"
	xSql = xSql & " 	 WHERE F_経費予算F.年月 BETWEEN '" & agstrRuiNenF & "' AND '" & agstrRuiNenT& "'"
	xSql = xSql & " 	 GROUP BY F_経費予算F.企業CD, F_経費予算F.店舗CD, F_経費予算F.科目CD) 累計予算"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       累計予算.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 累計予算.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 累計予算.企業CD)"

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 	(SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD, "
	xSql = xSql & " 	 SUM(F_経費実績F.実績金額) AS 実績合計"
	xSql = xSql & " 	 FROM F_経費実績F"
	xSql = xSql & "   	 WHERE F_経費実績F.年月日 BETWEEN '" & agstrRuiDateF & "' AND '" & agstrRuiDateT & "'"
	xSql = xSql & " 	 GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.科目CD) 累計実績"
	xSql = xSql & "  ON  (CASE WHEN SVF_損益計算書単月.科目CD=0 THEN SVF_損益計算書単月.集計科目CD ELSE SVF_損益計算書単月.科目CD END="
	xSql = xSql & "       累計実績.科目CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 累計実績.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 累計実績.企業CD)"
	
	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 合計CD=4"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd


	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'------------------------------------------------------------------------
' 					科目明細部作成(集計科目)					
'------------------------------------------------------------------------

	xSql = " UPDATE SVF_損益計算書単月"
	xSql = xSql & " SET "
	xSql = xSql & " 単月前年=ISNULL(損益計算書集計科目.前年実績,0),"
	xSql = xSql & " 単月予算=ISNULL(損益計算書集計科目.予算実績,0),"
	xSql = xSql & " 単月実績=ISNULL(損益計算書集計科目.実績実績,0),"
	xSql = xSql & " 単月前年比=CASE WHEN ISNULL(損益計算書集計科目.実績実績,0)=0 OR ISNULL(損益計算書集計科目.前年実績,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(損益計算書集計科目.実績実績,0)/ISNULL(損益計算書集計科目.前年実績,0)*100 END,"
	xSql = xSql & " 単月予算比=CASE WHEN ISNULL(損益計算書集計科目.実績実績,0)=0 OR ISNULL(損益計算書集計科目.予算実績,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(損益計算書集計科目.実績実績,0)/ISNULL(損益計算書集計科目.予算実績,0)*100 END,"
	xSql = xSql & " 累計前年=ISNULL(損益計算書集計科目.前年累計,0),"
	xSql = xSql & " 累計予算=ISNULL(損益計算書集計科目.予算累計,0),"
	xSql = xSql & " 累計実績=ISNULL(損益計算書集計科目.実績累計,0),"
	xSql = xSql & " 累計前年比=CASE WHEN ISNULL(損益計算書集計科目.実績累計,0)=0 OR ISNULL(損益計算書集計科目.前年累計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(損益計算書集計科目.実績累計,0)/ISNULL(損益計算書集計科目.前年累計,0)*100 END,"
	xSql = xSql & " 累計予算比=CASE WHEN ISNULL(損益計算書集計科目.実績累計,0)=0 OR ISNULL(損益計算書集計科目.予算累計,0)=0 THEN 0 "
	xSql = xSql & " 			    ELSE ISNULL(損益計算書集計科目.実績累計,0)/ISNULL(損益計算書集計科目.予算累計,0)*100 END"

	xSql = xSql & " FROM SVF_損益計算書単月 "
			
	xSql = xSql & " INNER JOIN"
	xSql = xSql & " 	(SELECT "
	xSql = xSql & " 		SESSIONID,作成日時,企業CD,店舗CD,集計科目CD,"
	xSql = xSql & " 		SUM(単月前年) AS 前年実績,"
	xSql = xSql & " 		SUM(単月予算) AS 予算実績,"
	xSql = xSql & " 		SUM(単月実績) AS 実績実績,"
	xSql = xSql & " 		SUM(累計前年) AS 前年累計,"
	xSql = xSql & " 		SUM(累計予算) AS 予算累計,"
	xSql = xSql & " 		SUM(累計実績) AS 実績累計"
	xSql = xSql & " 	FROM SVF_損益計算書単月"
	xSql = xSql & " 	WHERE 合計CD=4 AND 経費CD=0 "'AND 集計科目名称 IS NULL
	xSql = xSql & " 	GROUP BY SESSIONID,作成日時,企業CD,店舗CD,集計科目CD) 損益計算書集計科目 "
	xSql = xSql & "  ON  (SVF_損益計算書単月.集計科目CD = 損益計算書集計科目.集計科目CD) "
	xSql = xSql & "  AND (SVF_損益計算書単月.店舗CD = 損益計算書集計科目.店舗CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.企業CD = 損益計算書集計科目.企業CD)"
	xSql = xSql & "  AND (SVF_損益計算書単月.作成日時 = 損益計算書集計科目.作成日時)"
	xSql = xSql & "  AND (SVF_損益計算書単月.SESSIONID = 損益計算書集計科目.SESSIONID)"

	xSql = xSql & "	WHERE SVF_損益計算書単月.SESSIONID='" & agstrSessionID & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.経費CD=1 AND SVF_損益計算書単月.科目CD=0"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'------------------------------------------------------------------------
' 					販売管理費計作成		                              
'------------------------------------------------------------------------

	xSql = " INSERT INTO SVF_損益計算書単月"

	xSql = xSql & " (SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
	xSql = xSql & "  合計CD,合計名称,経費CD,"
	xSql = xSql & "  集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & "  単月前年,単月予算,単月実績,単月前年比,単月予算比,"
	xSql = xSql & "  累計前年,累計予算,累計実績,累計前年比,累計予算比)"

	xSql = xSql & " SELECT"
	xSql = xSql & " 	SESSIONID,作成日時,"
	xSql = xSql & " 	企業CD,店舗CD,店舗名称,"
	xSql = xSql & " 	5 合計CD,'販売管理費計' 合計名称,0 経費CD,"
	xSql = xSql & " 	0 集計科目CD,null 集計科目名称,0 科目CD,null 科目名称,0 行番号1,0 行番号2,"
	xSql = xSql & " 	SUM(単月前年),"
	xSql = xSql & " 	SUM(単月予算),"
	xSql = xSql & " 	SUM(単月実績),"
	xSql = xSql & " 	CASE WHEN SUM(単月実績)=0 OR SUM(単月前年)=0 THEN 0"
	xSql = xSql & " 		 ELSE SUM(単月実績)/SUM(単月前年)*100 END,"
	xSql = xSql & " 	CASE WHEN SUM(単月実績)=0 OR SUM(単月予算)=0 THEN 0"
	xSql = xSql & " 		 ELSE SUM(単月実績)/SUM(単月予算)*100 END,"
	xSql = xSql & " 	SUM(累計前年),"
	xSql = xSql & " 	SUM(累計予算),"
	xSql = xSql & " 	SUM(累計実績),"
	xSql = xSql & " 	CASE WHEN SUM(累計実績)=0 OR SUM(累計前年)=0 THEN 0"
	xSql = xSql & " 		 ELSE SUM(累計実績)/SUM(累計前年)*100 END,"
	xSql = xSql & " 	CASE WHEN SUM(累計実績)=0 OR SUM(累計予算)=0 THEN 0"
	xSql = xSql & " 		 ELSE SUM(累計実績)/SUM(累計予算)*100 END"
	
	xSql = xSql & " FROM SVF_損益計算書単月"
	
	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 合計CD=4 AND 科目CD=0 "
	xSql = xSql & "   AND 企業CD=" & agintKigyoCd
	xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,店舗CD,店舗名称"

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if


'------------------------------------------------------------------------
' 					営業利益作成			                             		
'------------------------------------------------------------------------

	xSql = "INSERT INTO SVF_損益計算書単月"

	xSql = xSql & "	(SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
	xSql = xSql & "	 合計CD,合計名称,経費CD,"
	xSql = xSql & "	 集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & "	 単月前年,単月予算,単月実績,単月前年比,単月予算比,"
	xSql = xSql & "	 累計前年,累計予算,累計実績,累計前年比,累計予算比)"

	xSql = xSql & "	SELECT"
	xSql = xSql & "		売上高.SESSIONID,売上高.作成日時,"
	xSql = xSql & "		売上高.企業CD,売上高.店舗CD,売上高.店舗名称,"
	xSql = xSql & "		6 合計CD,'営業利益',0,"
	xSql = xSql & "		0,null,0,null,0,0,"
	xSql = xSql & "		売上高.単月前年-売上原価.単月前年-販売管理費.単月前年,"
	xSql = xSql & "		売上高.単月予算-売上原価.単月予算-販売管理費.単月予算,"
	xSql = xSql & "		売上高.単月実績-売上原価.単月実績-販売管理費.単月実績,"
	xSql = xSql & "		CASE WHEN (売上高.単月実績-売上原価.単月実績-販売管理費.単月実績=0) OR"
	xSql = xSql & "	 			  (売上高.単月前年-売上原価.単月前年-販売管理費.単月前年=0)"
	xSql = xSql & "	         THEN 0"
	xSql = xSql & "			 ELSE (売上高.単月実績-売上原価.単月実績-販売管理費.単月実績)/"
	xSql = xSql & "	 			  (売上高.単月前年-売上原価.単月前年-販売管理費.単月前年)*100 END,"
	xSql = xSql & "		CASE WHEN (売上高.単月実績-売上原価.単月実績-販売管理費.単月実績=0) OR"
	xSql = xSql & "				  (売上高.単月予算-売上原価.単月予算-販売管理費.単月予算=0)"
	xSql = xSql & "	         THEN 0"
	xSql = xSql & "			 ELSE (売上高.単月実績-売上原価.単月実績-販売管理費.単月実績)/"
	xSql = xSql & "				  (売上高.単月予算-売上原価.単月予算-販売管理費.単月予算)*100 END,"

	xSql = xSql & "		売上高.累計前年-売上原価.累計前年-販売管理費.累計前年,"
	xSql = xSql & "		売上高.累計予算-売上原価.累計予算-販売管理費.累計予算,"
	xSql = xSql & "		売上高.累計実績-売上原価.累計実績-販売管理費.累計実績,"
	xSql = xSql & "		CASE WHEN (売上高.累計実績-売上原価.累計実績-販売管理費.累計実績=0) OR"
	xSql = xSql & "				  (売上高.累計前年-売上原価.累計前年-販売管理費.累計前年=0)"
	xSql = xSql & "	         THEN 0"
	xSql = xSql & "			 ELSE (売上高.累計実績-売上原価.累計実績-販売管理費.累計実績)/"
	xSql = xSql & "				  (売上高.累計前年-売上原価.累計前年-販売管理費.累計前年)*100 END,"
	xSql = xSql & "		CASE WHEN (売上高.累計実績-売上原価.累計実績-販売管理費.累計実績=0) OR"
	xSql = xSql & "				  (売上高.累計予算-売上原価.累計予算-販売管理費.累計予算=0) THEN 0"
	xSql = xSql & "			 ELSE (売上高.累計実績-売上原価.累計実績-販売管理費.累計実績)/"
	xSql = xSql & "				  (売上高.累計予算-売上原価.累計予算-販売管理費.累計予算)*100 END"

	xSql = xSql & "	FROM ("
	xSql = xSql & "		(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=1) 売上高 "
	
	xSql = xSql & "	INNER JOIN "
	xSql = xSql & "		(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=2) 売上原価"
	xSql = xSql & "	  ON	 (売上高.店舗CD = 売上原価.店舗CD)"
	xSql = xSql & "	  AND (売上高.企業CD = 売上原価.企業CD)"
	xSql = xSql & "	  AND (売上高.作成日時 = 売上原価.作成日時)"
	xSql = xSql & "	  AND (売上高.SESSIONID = 売上原価.SESSIONID)) "
	
	xSql = xSql & "	INNER JOIN "
	xSql = xSql & "		(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=5) 販売管理費"
	xSql = xSql & "	  ON  (売上原価.店舗CD = 販売管理費.店舗CD) "
	xSql = xSql & "	  AND (売上原価.企業CD = 販売管理費.企業CD) "
	xSql = xSql & "	  AND (売上原価.作成日時 = 販売管理費.作成日時)"
	xSql = xSql & "	  AND (売上原価.SESSIONID = 販売管理費.SESSIONID)"
	
	xSql = xSql & "	WHERE 売上高.SESSIONID='" & agstrSessionID & "'" 
	xSql = xSql & "	  AND 売上高.作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 売上高.企業CD=" & agintKigyoCd
	
	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	

'------------------------------------------------------------------------
'  閉店済店舗で、実績がない店舗のﾃﾞｰﾀを削除			                              
'------------------------------------------------------------------------

	xSql = "DELETE FROM SVF_損益計算書単月"
	
	xSql = xSql & " WHERE SVF_損益計算書単月.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.作成日時  = '" & agstrSysDate & "'"	
	xSql = xSql & "   AND 企業CD=" & agintKigyoCd
	xSql = xSql & "   AND 店舗CD IN ("
	
	xSql = xSql & "        SELECT distinct SVF_損益計算書単月.店舗CD FROM SVF_損益計算書単月"
	'売上総利益判定用JOIN
	xSql = xSql & "        LEFT JOIN "
	xSql = xSql & "          (SELECT * FROM SVF_損益計算書単月 "
	xSql = xSql & "           WHERE 合計CD=3"
	xSql = xSql & "             AND (累計前年<>0 or 累計予算<>0 or 累計実績<>0)) WK_売上総利益"
	xSql = xSql & "	         ON  (SVF_損益計算書単月.店舗CD = WK_売上総利益.店舗CD) "
	xSql = xSql & "	         AND (SVF_損益計算書単月.企業CD = WK_売上総利益.企業CD) "
	xSql = xSql & "	         AND (SVF_損益計算書単月.作成日時 = WK_売上総利益.作成日時)"
	xSql = xSql & "	         AND (SVF_損益計算書単月.SESSIONID = WK_売上総利益.SESSIONID)"
	'営業利益判定用JOIN
	xSql = xSql & "        LEFT JOIN "
	xSql = xSql & "          (SELECT * FROM SVF_損益計算書単月"
	xSql = xSql & "           WHERE 合計CD=6"
	xSql = xSql & "             AND (累計前年<>0 or 累計予算<>0 or 累計実績<>0)) WK_営業利益"
	xSql = xSql & "	         ON  (SVF_損益計算書単月.店舗CD = WK_営業利益.店舗CD) "
	xSql = xSql & "	         AND (SVF_損益計算書単月.企業CD = WK_営業利益.企業CD) "
	xSql = xSql & "	         AND (SVF_損益計算書単月.作成日時 = WK_営業利益.作成日時)"
	xSql = xSql & "	         AND (SVF_損益計算書単月.SESSIONID = WK_営業利益.SESSIONID)"
	'閉店判定用JOIN
	xSql = xSql & "        LEFT JOIN M_店舗詳細"
	xSql = xSql & "          ON  SVF_損益計算書単月.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "          AND SVF_損益計算書単月.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "        LEFT JOIN M_企業修正"
	xSql = xSql & "          ON SVF_損益計算書単月.企業CD = M_企業修正.企業CD "
			
	xSql = xSql & "        WHERE WK_売上総利益.SESSIONID is null"
	xSql = xSql & "          AND WK_営業利益.SESSIONID is null"

	xSql = xSql & "          AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "               THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "               ELSE '9999/99/99' END) < '" & request("hidBaseDate") & "'"		
	
	xSql = xSql & "          AND SVF_損益計算書単月.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "          AND SVF_損益計算書単月.作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "          AND SVF_損益計算書単月.企業CD=" & agintKigyoCd
	xSql = xSql & "         )"
	
	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if


'----------------------------------------------
'　企業情報をUPDATE
'----------------------------------------------		

	xSql = "UPDATE SVF_損益計算書単月 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	xSql = xSql & ",企業名称R=WK_企業名称R"
	xSql = xSql & ",店舗名称=WK_店舗名称"
	xSql = xSql & ",対象年月='" & left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度" & "'"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & apstrItemKigyoCD_L & " WK_企業CDL," & apstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & apstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & apstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVF_損益計算書単月 WK_TBL "
	xSql = xSql & apstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVF_損益計算書単月.SESSIONID"
	xSql = xSql & "   AND WK_TBL.作成日時= SVF_損益計算書単月.作成日時"
	xSql = xSql & "   AND WK_TBL.企業CD=SVF_損益計算書単月.企業CD"
	xSql = xSql & "   AND WK_TBL.店舗CD=SVF_損益計算書単月.店舗CD"
	xSql = xSql & "   AND SVF_損益計算書単月.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd
	

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if


'------------------------------------------------------------------------
' 					総合計作成			                             	
'------------------------------------------------------------------------

	'店舗選択なしのみ総合計を登録する
	IF Instr(request("selTenpo"),"NOSELECT")>0 and agstrProcId <> 3 then 'SVR時は、全体での総合計を出力

		xSql = "INSERT INTO SVF_損益計算書単月"
		
		xSql = xSql & "	(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R,店舗CD,店舗名称,対象年月,"
		xSql = xSql & "	合計CD,合計名称,経費CD,"
		xSql = xSql & "	集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
		xSql = xSql & "	単月前年,単月予算,単月実績,単月前年比,単月予算比,"
		xSql = xSql & "	累計前年,累計予算,累計実績,累計前年比,累計予算比)"
		
		xSql = xSql & "	SELECT"
		xSql = xSql & "		SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R,99999,'総合計',対象年月, "
		xSql = xSql & "		合計CD,合計名称,経費CD,"
		xSql = xSql & "		集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
		xSql = xSql & "		SUM(単月前年),SUM(単月予算),SUM(単月実績),"
		xSql = xSql & "		CASE WHEN (SUM(単月実績)=0 OR SUM(単月前年)=0) THEN 0"
		xSql = xSql & "			ELSE (SUM(単月実績)/SUM(単月前年))*100 END,"
		xSql = xSql & "		CASE WHEN (SUM(単月実績)=0 OR SUM(単月予算)=0) THEN 0"
		xSql = xSql & "			ELSE (SUM(単月実績)/SUM(単月予算))*100 END,"
		
		xSql = xSql & "		SUM(累計前年),SUM(累計予算),SUM(累計実績),"
		xSql = xSql & "		CASE WHEN (SUM(累計実績)=0 OR SUM(累計前年)=0) THEN 0"
		xSql = xSql & "			ELSE (SUM(累計実績)/SUM(累計前年))*100 END,"
		xSql = xSql & "		CASE WHEN (SUM(累計実績)=0 OR SUM(累計予算)=0) THEN 0"
		xSql = xSql & "			ELSE (SUM(累計実績)/SUM(累計予算))*100 END"

		xSql = xSql & "	FROM SVF_損益計算書単月 "

		xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
		xSql = xSql & "   AND 企業CD=" & agintKigyoCd
				
		xSql = xSql & "	GROUP BY "
		xSql = xSql & "	SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R,対象年月,合計CD,合計名称,"
		xSql = xSql & "	経費CD,集計科目CD,集計科目名称,"
		xSql = xSql & "	科目CD,科目名称,行番号1,行番号2"
			
		'SQL実行
		objConn.EXECUTE xSql
	
		If err <> 0 Then
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			exit function	
		end if

	END if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'------------------------------------------------------------------------
' 						構成比			                              	
'------------------------------------------------------------------------

	xSql = "UPDATE SVF_損益計算書単月"
	xSql = xSql & "	SET "
	xSql = xSql & "	単月構成比=CASE WHEN ISNULL(SVF_損益計算書単月.単月実績,0)=0 OR ISNULL(売上高.単月実績,0)=0"
	xSql = xSql & "	                THEN 0"
	xSql = xSql & "				    ELSE ISNULL(SVF_損益計算書単月.単月実績,0)/ISNULL(売上高.単月実績,0)*100 END,"
	xSql = xSql & "	累計構成比=CASE WHEN ISNULL(SVF_損益計算書単月.累計実績,0)=0 OR ISNULL(売上高.累計実績,0)=0"
	xSql = xSql & "	                THEN 0"
	xSql = xSql & "				    ELSE ISNULL(SVF_損益計算書単月.累計実績,0)/ISNULL(売上高.累計実績,0)*100 END"

	xSql = xSql & "	FROM SVF_損益計算書単月"
	
	xSql = xSql & "	LEFT JOIN "
	xSql = xSql & "		(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=1) 売上高"
	xSql = xSql & "	 ON  (SVF_損益計算書単月.店舗CD = 売上高.店舗CD)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.企業CD = 売上高.企業CD)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.作成日時 = 売上高.作成日時)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.SESSIONID = 売上高.SESSIONID)"

	xSql = xSql & "	WHERE SVF_損益計算書単月.SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "	  AND SVF_損益計算書単月.作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.企業CD=" & agintKigyoCd

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afWorkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
		
	afWorkInsert = true

end function
%>

<%
function afGokeiInsert()
'************************************************************************
'*  関数名　　: function afGokeiInsert() 
'*  版数　　　: 001
'*  機能概要　: SVR時、全体の総合計出力
'*  引数　　　: 
'*  戻り値　　: SQL_NG、SQL_DATA_NONE、SQL_SUCCESS
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim xSql

	afGokeiInsert = false

	xSql = "INSERT INTO SVF_損益計算書単月"
		
	xSql = xSql & "	(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R,店舗CD,店舗名称,対象年月,"
	xSql = xSql & "	合計CD,合計名称,経費CD,"
	xSql = xSql & "	集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & "	単月前年,単月予算,単月実績,単月前年比,単月予算比,"
	xSql = xSql & "	累計前年,累計予算,累計実績,累計前年比,累計予算比)"
		
	xSql = xSql & "	SELECT"
	xSql = xSql & "		SESSIONID,作成日時,99999999,企業CDL,企業名称L,企業名称R,99999,'総合計',対象年月, "
	xSql = xSql & "		合計CD,合計名称,経費CD,"
	xSql = xSql & "		集計科目CD,集計科目名称,科目CD,科目名称,行番号1,行番号2,"
	xSql = xSql & "		SUM(単月前年),SUM(単月予算),SUM(単月実績),"
	xSql = xSql & "		CASE WHEN (SUM(単月実績)=0 OR SUM(単月前年)=0) THEN 0"
	xSql = xSql & "			ELSE (SUM(単月実績)/SUM(単月前年))*100 END,"
	xSql = xSql & "		CASE WHEN (SUM(単月実績)=0 OR SUM(単月予算)=0) THEN 0"
	xSql = xSql & "			ELSE (SUM(単月実績)/SUM(単月予算))*100 END,"
		
	xSql = xSql & "		SUM(累計前年),SUM(累計予算),SUM(累計実績),"
	xSql = xSql & "		CASE WHEN (SUM(累計実績)=0 OR SUM(累計前年)=0) THEN 0"
	xSql = xSql & "			ELSE (SUM(累計実績)/SUM(累計前年))*100 END,"
	xSql = xSql & "		CASE WHEN (SUM(累計実績)=0 OR SUM(累計予算)=0) THEN 0"
	xSql = xSql & "			ELSE (SUM(累計実績)/SUM(累計予算))*100 END"

	xSql = xSql & "	FROM SVF_損益計算書単月 "

	xSql = xSql & "	WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
				
	xSql = xSql & "	GROUP BY "
	xSql = xSql & "	SESSIONID,作成日時,企業CDL,企業名称L,企業名称R,対象年月,合計CD,合計名称,"
	xSql = xSql & "	経費CD,集計科目CD,集計科目名称,"
	xSql = xSql & "	科目CD,科目名称,行番号1,行番号2"
			
	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGokeiInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if


'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	xSql = "UPDATE SVF_損益計算書単月"
	xSql = xSql & "	SET "
	xSql = xSql & "	単月構成比=CASE WHEN ISNULL(SVF_損益計算書単月.単月実績,0)=0 OR ISNULL(売上高.単月実績,0)=0"
	xSql = xSql & "	                THEN 0"
	xSql = xSql & "				    ELSE ISNULL(SVF_損益計算書単月.単月実績,0)/ISNULL(売上高.単月実績,0)*100 END,"
	xSql = xSql & "	累計構成比=CASE WHEN ISNULL(SVF_損益計算書単月.累計実績,0)=0 OR ISNULL(売上高.累計実績,0)=0"
	xSql = xSql & "	                THEN 0"
	xSql = xSql & "				    ELSE ISNULL(SVF_損益計算書単月.累計実績,0)/ISNULL(売上高.累計実績,0)*100 END"

	xSql = xSql & "	FROM SVF_損益計算書単月"
	
	xSql = xSql & "	LEFT JOIN "
	xSql = xSql & "		(SELECT * FROM SVF_損益計算書単月 WHERE 合計CD=1) 売上高"
	xSql = xSql & "	 ON  (SVF_損益計算書単月.店舗CD = 売上高.店舗CD)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.企業CD = 売上高.企業CD)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.作成日時 = 売上高.作成日時)"
	xSql = xSql & "	 AND (SVF_損益計算書単月.SESSIONID = 売上高.SESSIONID)"

	xSql = xSql & "	WHERE SVF_損益計算書単月.SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "	  AND SVF_損益計算書単月.作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND SVF_損益計算書単月.店舗CD=99999"

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGokeiInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function	
	end if

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
		
	afGokeiInsert = true

end function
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
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim xSql
Dim apintRecCnt
Dim agstrKamoku()

	afKamokuChk = SQL_NG
	
	'科目マスタからデータ取得
	xSql = "SELECT COUNT(*) AS 一致件数,"
	xSql = 	xSql & " (SELECT COUNT(科目CD)"
	xSql = 	xSql & "   FROM M_科目"
	xSql = 	xSql & "   WHERE"
	xSql = 	xSql & "   企業CD=" & clng(apKigyoCd1) & " AND"
	xSql = 	xSql & "   経費区分=1"
	xSql = 	xSql & "  ) AS 件数1,"
	xSql = 	xSql & " (SELECT COUNT(科目CD)"
	xSql = 	xSql & "   FROM M_科目"
	xSql = 	xSql & "   WHERE"
	xSql = 	xSql & "   企業CD=" & clng(apKigyoCd2) & " AND"
	xSql = 	xSql & "   経費区分=1"
	xSql = 	xSql & "  ) AS 件数2"
	xSql = 	xSql & " FROM "
	xSql = 	xSql & " (SELECT "
	xSql = 	xSql & " 科目CD, 集計科目CD, 科目名称, 行番号"
	xSql = 	xSql & " FROM M_科目"
	xSql = 	xSql & " WHERE"
	xSql = 	xSql & " 企業CD=" & clng(apKigyoCd1) & " AND"
	xSql = 	xSql & " 経費区分=1"
	xSql = 	xSql & " ) TABLE1"
	xSql = 	xSql & " INNER JOIN"
	xSql = 	xSql & " (SELECT "
	xSql = 	xSql & " 科目CD, 科目名称, 集計科目CD, 行番号"
	xSql = 	xSql & " FROM M_科目"
	xSql = 	xSql & " WHERE"
	xSql = 	xSql & " 企業CD=" & clng(apKigyoCd2) & " AND"
	xSql = 	xSql & " 経費区分=1"
	xSql = 	xSql & " ) TABLE2"
	xSql = 	xSql & " ON (TABLE1.集計科目CD = TABLE2.集計科目CD"
	xSql = 	xSql & " and TABLE1.科目CD = TABLE2.科目CD"
	xSql = 	xSql & " and TABLE1.科目名称 = TABLE2.科目名称"
	xSql = 	xSql & " and TABLE1.行番号 = TABLE2.行番号)"
	
	select case cfMkArraySearchData(xSql,apintRecCnt,agstrKamoku,false)
	case SQL_NG
	'エラー
		afKamokuChk = SQL_NG
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afKamokuChk(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		afKamokuChk = SQL_DATA_NONE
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
''function afGetData()
'''************************************************************************
'''*  関数名　　: function afGetData()
'''*  版数　　　: 001
'''*  機能概要　: ｽﾄｱﾄﾞ実行・ﾜｰｸﾌｧｲﾙ作成
'''*  引数　　　: 無し
'''*  戻り値　　: 
'''*  備考　　　:
'''*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'''************************************************************************
''Dim apintErr				'ｴﾗｰｺｰﾄﾞ
''Dim apobjCommand			'ｺﾏﾝﾄﾞ
''
''	afGetData = false
''
''	agstrSysDate = cfSetDatetime()				'ｼｽﾃﾑ日付	
''	agstrSessionID = Session.SessionID			'SESSIONID
''
'''ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
''On Error Resume Next
''
''	'DB接続
''	call cfConnectDatabase
''
''	'ｵﾌﾞｼﾞｪｸﾄ生成
''	Set apobjCommand = Server.CreateObject ("ADODB.Command")
''	
''	'PF_損益計算書単月
''	With apobjCommand
''		'ｺﾈｸﾄ
''		Set .ActiveConnection = objConn
''		'TimeOut時間の設定
''		.CommandTimeout = SQL_TIMEOUT
''		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
''		.CommandType = 4
''		'ｽﾄｱﾄﾞ名設定	
''		'.CommandText = "PF_損益計算書単月"
''		.CommandText = "PF_損益計算書単月_SVF"
''		'ﾊﾟﾗﾒｰﾀ設定
''		.Parameters.Append .CreateParameter("Return_Value",3,4)									'戻り値
''		.Parameters.Append .CreateParameter("varSessionID",200,1,20,trim(agstrSessionID))		'ｾｯｼｮﾝID
''		.Parameters.Append .CreateParameter("varSysDate",200,1,19,trim(agstrSysDate))			'作成日時
''		.Parameters.Append .CreateParameter("KigyoCd",3,1,,trim(agintKigyoCd))					'企業CD
''		.Parameters.Append .CreateParameter("TenpoCd",200,1,4000,trim(agstrTenpoData))			'店舗CD
''		.Parameters.Append .CreateParameter("varNen",200,1,7,trim(agstrNengetu))				'累計年月TO
''		.Parameters.Append .CreateParameter("varDateF",200,1,10,trim(agstrDateF))				'年月日FROM
''		.Parameters.Append .CreateParameter("varDateT",200,1,10,trim(agstrDateT))				'年月日TO
''		.Parameters.Append .CreateParameter("varRuiNenF",200,1,7,trim(agstrRuiNenF))			'累計年月FROM
''		.Parameters.Append .CreateParameter("varRuiNenT",200,1,7,trim(agstrNengetu))			'累計年月FROM
''		.Parameters.Append .CreateParameter("varRuiDateF",200,1,10,trim(agstrRuiDateF))			'累計年月日FROM
''		.Parameters.Append .CreateParameter("varRuiDateT",200,1,10,trim(agstrDateT))			'累計年月日TO
''		.Parameters.Append .CreateParameter("NoSelect",3,1,,trim(agintNoSelect))				'店舗選択なしﾌﾗｸﾞ
''
''		'実行
''		.Execute
''
''	End With
''		
''	'ｴﾗｰｺｰﾄﾞｾｯﾄ
''	apintErr = apobjCommand.Parameters("Return_Value").value
''	
''	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
''	call cfCloseDatabase
''
''	if apintErr = 99 then				'ｴﾗｰ時
''		call asErrorHTML(WORK_SET_ERR)	
''		exit function
''	elseif apintErr = -100 or (apintErr = "" or isnull(apintErr)=true) then			'ﾃﾞｰﾀ無し時 
'''		call asErrorHTML(SQL_DATA_NONE)
'''		exit function	
''	end if
''	
''	afGetData = true
''	
''end function
%>	

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

	xSql = "SELECT * "
	xSql = xSql & ",Right('00000000'+convert(varchar,企業CD),9)+Right('00000'+convert(varchar,店舗CD),5) As 改ページキー"
	xSql = xSql & " FROM SVF_損益計算書単月"
	
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " ORDER BY case when 企業CD=" & Session("wk_ComCD") & " then 0 else 企業CD end,店舗CD,合計CD,行番号1,行番号2"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(SQL_DATA_NONE)
			
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false, agstrSysDate)
			end if
			Exit Function
	End Select

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
		
		
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr060.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false, agstrSysDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	CommandReadrawOK();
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
	
	afReportHTML = True

End Function
%>
<%
''sub afOpenRpt()
'''************************************************************************
'''*  関数名　　: sub afOpenRpt() 
'''*  版数　　　: 001
'''*  機能概要　: レポート表示
'''*  引数　　　: 無し
'''*  戻り値　　: 無し
'''*  備考　　　:
'''*  更新履歴　: 2002/03/14 Ver 001 版数を001とする  by 林田
'''************************************************************************
''	Dim apstrSql
''
''	'①データベース接続
''	call cfConnectDatabase
''	
''	'②レポート表示
''	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
''	'★★★★ここから★★★★★
''
'''	Set rptServer = CreateObject("rptSoneki.ReportServer")
'' 	Set rptServer = CreateObject(AR_GFR060 & ".ReportServer")
''			
''	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
''	rptServer.CommandTime= RPT_TIMEOUT
''
''	rptServer.Report = cint(RPT_GFR060)
''
''	rptServer.EnhancedLogging=False
''	rptServer.RptPath = RPT_OUTPUT_PATH
''		
''	'-----ﾜｰｸ抽出SQL
''	apstrSql = "SELECT * FROM WF_損益計算書単月"
''	apstrSql = apstrSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
''	apstrSql = apstrSql & " AND 作成日時 = '" & agstrSysDate & "'"
''	apstrSql = apstrSql & " ORDER BY 企業CD,店舗CD,合計CD,行番号1,行番号2"
''	
''	rptServer.SQL = apstrSql				
''
''	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
''	rptServer.PagePtn = Request("hidPage")
''	rptServer.DatePtn = Request("hidDate")
''	rptServer.timePtn = Request("hidTime")
''
'''	rptServer.gfr060_KigyoCd = agintKigyoCd
'''	rptServer.gfr060_KigyoNm = Session("wk_ComName")	
''	rptServer.gfr060_Nengetu = left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度"
''	'レポートを作成します。
''	bRunSuccess = rptServer.RunReport()
''
''	fName = rptServer.FileName
''				
''	If  bRunSuccess  Then ' 成功
''			
''		'ActiveX Controlのコードを作成します。
''		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
''			
''	Else '<!-- rptServer.RunReport() 失敗 -->
''			
''		Call SendRunReportError()
''	End If
''			
''	Set rptServer = Nothing
''
''	Call CloseAndCleanup()
''
''	'★★★★ここまで★★★★★
''
''    '③データベース接続解除
''	call cfCloseDatabase
''
''	
''end sub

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
Dim apstrYear
Dim apstrMonth
Dim apstrDay
Dim apstrDate
Dim apstrNensyoDate

	afGetShimebi = false
	
	'企業マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月 " _
			 & "FROM M_企業 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,false)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGetShimebi(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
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
	
	'年月度より年度を求める
	apstrYear = cfGetTaisyoNendo(agstrNengetu,agstrShimebi(4,0),agstrShimebi(3,0),agstrShimebi(2,0),agstrShimebi(1,0))

	'---------------------------------------------------
	'	①年度/決算月/決算日+1日
	'	②選択年月/決算日+1日
	'		①>②のとき、①-1年/決算月/決算日+1日
	'		①<=②のとき、①/決算月/決算日+1日
	'---------------------------------------------------
	if agstrShimebi(3,0) = "99" then
		apstrDay = "01"
		apstrMonth = DateAdd("m",1,apstrYear & "/" & right("00" & cint(agstrShimebi(4,0)),2) & "/01")
		apstrMonth = right("00" & DatePart("m",apstrMonth),2)
	else
		apstrDay = right("00" & cint(agstrShimebi(3,0)) + 1,2)
		apstrMonth = right("00" & agstrShimebi(4,0),2)
	end if

	apstrNensyoDate = apstrYear & "/" & apstrMonth & "/" & apstrDay
	apstrDate = agstrNengetu & "/" & apstrDay

	'累計年初日
	if cstr(apstrNensyoDate) > cstr(apstrDate) then
		agstrRuiDateF = DateAdd("yyyy",-1,cdate(apstrNensyoDate))
	else
		agstrRuiDateF = apstrNensyoDate
	end if

	'累計年度初の月
	agstrRuiNenF = apstrYear & "/" & apstrMonth


	agstrRuiDateT = agstrDateT
	agstrRuiNenT = agstrNengetu

	'前年月日セット
	agstrZenDateF=format(DateAdd("yyyy",-1,cdate(agstrDateF)),"YYYY/MM/DD")
	agstrZenDateT=format(DateAdd("yyyy",-1,cdate(agstrDateT)),"YYYY/MM/DD")

	'前年月セット
	agstrZenNen=format(DateAdd("yyyy",-1,cdate(agstrNengetu & "/01")),"YYYY/MM")

	'前累計年月日セット
	agstrRuiZenDateF=format(DateAdd("yyyy",-1,cdate(agstrRuiDateF)),"YYYY/MM/DD")
	agstrRuiZenDateT=format(DateAdd("yyyy",-1,cdate(agstrRuiDateT)),"YYYY/MM/DD")

	'前累計年月セット
	agstrRuiZenNenF=format(DateAdd("yyyy",-1,cdate(agstrRuiNenF)),"YYYY/MM")
	agstrRuiZenNenT=format(DateAdd("yyyy",-1,cdate(agstrRuiNenT)),"YYYY/MM")

	'前月セット（在庫の翌月判定用）
	agstrYokuNen=format(DateAdd("m",-1,cdate(agstrNengetu)),"YYYY/MM")
	agstrZenYokuNen=format(DateAdd("m",-1,cdate(agstrZenNen)),"YYYY/MM")

	afGetShimebi = true
	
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

	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	CommandReadrawOK();
//-->
</script>
<%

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

