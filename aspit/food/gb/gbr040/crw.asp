<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビュー実行後のコマンド画面の変更処理 → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp";
}

-->
</script>
<%
Const RPT_NAME = "gbr040r100.ReportServer"

Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agstrDateTime		'作成日時

Dim agstrNengetu		'年月
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO
Dim agstrDateFPA		'日付FROM
Dim agstrDateTPA		'日付TO
Dim agstrNengetuRuikei

Dim agstrSelTenpo		'選択店舗CD
Dim agintSelTenpoCnt	'選択店舗件数
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim aglngHasu			'端数処理

Dim agintJugyoinKbn			'社員区分
Dim agintSort

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	agstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	agintJugyoinKbn	= Request("rdoJugyoin")
	agintSort = request("selSort")
	agstrDateTime   = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	if (agintTenpoKbn = 1) then
	'本部
		agstrSelTenpo	= Request("selTenpo")	'選択店舗CD 
	else
	'店舗
		agstrSelTenpo	= Request("hidTenpoCd")	'店舗CD
	end if
	
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
		
	'操作監視履歴
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrDateTime)
	end if
	
	'締日取得
	if not afGetShimebi then exit sub
	
	call afGetData
	

end sub
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 実績ファイルよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: レスポンス改善のため未使用
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*           : 2001/10/31 Ver 002  by 宮城 締日PAに対応
'*           : 2003/10/09 Ver 002  by 山村 レスポンス改善
'*  　　　　  : 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apstrWhereTenpo
Dim apstrNenmatu
Dim apintidx
Dim apstrKensaku()
Dim apintTemp
Dim apintFlg 
Dim apintPAFlg 
Dim apstrDateF
Dim apstrDateT
Dim apstrKeisanStr
Dim apstrHasu
Dim apint
Dim index
Dim xCnt
Dim xFullCnt

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM		


	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆

	if (agstrSelTenpo = "0") then
		apstrWhereTenpo = ""
	else
		apstrWhereTenpo = "and B_勤怠F.店舗CD In (" & agstrSelTenpo & ") "
	end if
	
	xFullCnt=0
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆追加 miyagi  start
	
	'人件費累計用の年月(default)
	agstrNengetuRuikei = agstrNengetu
	apstrKeisanStr = left(agstrNengetu,4) & "/01/01"
	
	for apintidx = 0 to 1
		'勤怠締集計Fから近似値検索
		agstrsql = "select 年月 from B_勤怠締集計F where " 
		if apintidx = 0 then
			agstrsql = agstrsql & "社員区分 = 0 " 
		else
			agstrsql = agstrsql & "社員区分 <> 0 " 
		end if
		agstrsql = agstrsql & "AND 企業CD = " & agintKigyoCd & " AND 年月 <= '" & agstrNengetu &  "' AND 年月 >= '" & left(agstrNengetu,4) & "/01'"
		agstrsql = agstrsql & " order by 年月 desc"
		'検索データの取得
		select case cfMkArraySearchData(agstrSQL,apintTemp,apstrKensaku,True)
		case SQL_NG
		'エラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		case SQL_DATA_NONE
		'検索データ無し
			if apintidx = 0 then	'社員
				apintFlg = 0
			else					'PA
				apintPAFlg = 0
			end if
		case SQL_SUCCESS
		'検索データあり
			if apintidx = 0 then	'社員
				if agstrNengetu = apstrKensaku(0,0) then
					apintFlg = 1
				else
					apintFlg = 2
					agstrNengetuRuikei = apstrKensaku(0,0)	'勤怠締集計Fの近年月
					call csGetGetudoDate(apstrKensaku(0,0),agstrShimebi(0,0),agstrShimebi(1,0),apstrDateF,apstrDateT)
					apstrKeisanStr =  format(dateadd("d",1,apstrDateT),"yyyy/mm/dd")	'近年月の次月から集計するために次月開始日取得
				end if
			else					'PA
				if agstrNengetu = apstrKensaku(0,0) then
					apintPAFlg = 1
				else
					apintPAFlg = 2
					call csGetGetudoDate(apstrKensaku(0,0),agstrShimebi(3,0),agstrShimebi(4,0),apstrDateF,apstrDateT)	
				end if
			end if
		end select
	next
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆ end
	
	'if agstrDateT>left(agstrDateF,4) & "/12/31" then
	'	apstrNenmatu=left(agstrDateF,4) & "/12/31"
	'else
	'	apstrNenmatu=agstrDateT
	'end if

	'該当データチェック
'    agstrSQL = "SELECT M_店舗.店舗CD, M_店舗.店舗名称, B_勤怠F.社員CD, M_社員.氏名, "
'    agstrSQL = agstrSQL & "CASE M_社員.社員区分 WHEN 0 THEN '社員' WHEN 1 THEN 'パート' WHEN 2 THEN 'アルバイト' END as 社員区分名,"
'    agstrSQL = agstrSQL & "Sum(CASE B_勤怠F.勤務区分 WHEN 0 THEN 1 WHEN 1 THEN 1 ELSE 0 END) as 出勤日数,"
'    agstrSQL = agstrSQL & "Sum(CASE B_勤怠F.勤務区分 WHEN 3 THEN 1 ELSE 0 END) as 有給日数,"
'    agstrSQL = agstrSQL & "Sum(CASE B_勤怠F.勤務区分 WHEN 5 THEN 1 ELSE 0 END) as 欠勤日数,"
'    agstrSQL = agstrSQL & "Sum(B_勤怠F.実労働時間) AS 実労働時間の合計, "
'    agstrSQL = agstrSQL & "Sum(B_勤怠F.単価1時間) AS 単価1時間の合計, "
'    agstrSQL = agstrSQL & "Sum(B_勤怠F.単価2時間) AS 単価2時間の合計, "
'    agstrSQL = agstrSQL & "Sum(B_勤怠F.単価3時間) AS 単価3時間の合計, "
'    agstrSQL = agstrSQL & "Sum(B_勤怠F.単価4時間) AS 単価4時間の合計, "
'    agstrSQL = agstrSQL & "Sum(CASE WHEN (B_勤怠F.年月日<M_社員.新単価開始日 OR M_社員.新単価開始日 Is Null OR M_社員.新単価開始日='' OR M_社員.新単価開始日='9999/99/99') THEN "
'    agstrSQL = agstrSQL & "(M_社員.単価1 * B_勤怠F.単価1時間) + (M_社員.単価2 * B_勤怠F.単価2時間) + (M_社員.単価3 * B_勤怠F.単価3時間) + (M_社員.単価4 * B_勤怠F.単価4時間) "
'    agstrSQL = agstrSQL & "ELSE "
'    agstrSQL = agstrSQL & "(M_社員.新単価1 * B_勤怠F.単価1時間) + (M_社員.新単価2 * B_勤怠F.単価2時間) + (M_社員.新単価3 * B_勤怠F.単価3時間) + (M_社員.新単価4 * B_勤怠F.単価4時間) "
'    agstrSQL = agstrSQL & "END) as 人件費,"
'    agstrSQL = agstrSQL & "人件費累計.人件費合計 "
'    agstrSQL = agstrSQL & "FROM "
'    agstrSQL = agstrSQL & "(SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,M_店舗.店舗CD,"
'    agstrSQL = agstrSQL & "Sum(CASE WHEN (B_勤怠F.年月日<M_社員.新単価開始日 OR M_社員.新単価開始日 Is Null OR M_社員.新単価開始日='' OR M_社員.新単価開始日='9999/99/99') THEN "
'    agstrSQL = agstrSQL & "(M_社員.単価1 * B_勤怠F.単価1時間) + (M_社員.単価2 * B_勤怠F.単価2時間) + (M_社員.単価3 * B_勤怠F.単価3時間) + (M_社員.単価4 * B_勤怠F.単価4時間) "
'    agstrSQL = agstrSQL & "ELSE "
'    agstrSQL = agstrSQL & "(M_社員.新単価1 * B_勤怠F.単価1時間) + (M_社員.新単価2 * B_勤怠F.単価2時間) + (M_社員.新単価3 * B_勤怠F.単価3時間) + (M_社員.新単価4 * B_勤怠F.単価4時間) "
'    agstrSQL = agstrSQL & "END) as 人件費合計 "
'    agstrSQL = agstrSQL & "FROM (B_勤怠F INNER JOIN M_店舗 ON B_勤怠F.企業CD = M_店舗.企業CD) "
'    agstrSQL = agstrSQL & "INNER JOIN M_社員 ON "
'    agstrSQL = agstrSQL & "(B_勤怠F.社員CD = M_社員.社員CD) AND "
'    agstrSQL = agstrSQL & "(B_勤怠F.店舗CD = M_店舗.店舗CD) AND "
'    agstrSQL = agstrSQL & "(M_店舗.企業CD = M_社員.企業CD) "
'    agstrSQL = agstrSQL & "WHERE B_勤怠F.企業CD = " & agintKigyoCd & " " & apstrWhereTenpo & " "
'    agstrSQL = agstrSQL & "and B_勤怠F.年月日 >= '" & Left(agstrDateF, 4) & "/01/01' and B_勤怠F.年月日 <= '" & agstrDateT & "' "
'    agstrSQL = agstrSQL & "GROUP BY M_店舗.店舗CD,M_店舗.店舗名称,B_勤怠F.社員CD,M_社員.氏名,"
'    agstrSQL = agstrSQL & "M_社員.社員区分,B_勤怠F.企業CD,B_勤怠F.社員CD "
'    agstrSQL = agstrSQL & ") "
'    agstrSQL = agstrSQL & "AS 人件費累計 INNER JOIN "
'    agstrSQL = agstrSQL & "((B_勤怠F INNER JOIN "
'    agstrSQL = agstrSQL & "M_店舗 ON "
'    agstrSQL = agstrSQL & "(B_勤怠F.店舗CD = M_店舗.店舗CD) AND "
'    agstrSQL = agstrSQL & "(B_勤怠F.企業CD = M_店舗.企業CD)) "
'    agstrSQL = agstrSQL & "INNER JOIN "
'    agstrSQL = agstrSQL & "M_社員 ON "
'    agstrSQL = agstrSQL & "(B_勤怠F.社員CD = M_社員.社員CD) AND "
'    agstrSQL = agstrSQL & "(M_店舗.企業CD = M_社員.企業CD)) ON "
'    agstrSQL = agstrSQL & "(人件費累計.社員CD = M_社員.社員CD) AND "
'    agstrSQL = agstrSQL & "(人件費累計.店舗CD = M_店舗.店舗CD) AND "
'    agstrSQL = agstrSQL & "(人件費累計.企業CD = M_店舗.企業CD) "
'    agstrSQL = agstrSQL & "WHERE B_勤怠F.企業CD = " & agintKigyoCd & " " & apstrWhereTenpo & " "
'    agstrSQL = agstrSQL & "and B_勤怠F.年月日 >= '" & agstrDateF & "' and B_勤怠F.年月日 <= '" & agstrDateT & "' "
'    agstrSQL = agstrSQL & "GROUP BY M_店舗.店舗CD,M_店舗.店舗名称,B_勤怠F.社員CD,M_社員.氏名,"
'    agstrSQL = agstrSQL & "M_社員.社員区分,人件費累計.人件費合計 "
'    agstrSQL = agstrSQL & "ORDER BY M_店舗.店舗CD,B_勤怠F.社員CD"

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆端数処理対応 miyagi
	SELECT CASE aglngHasu
	CASE "0"	'切上げ
		apstrHasu = "CEILING"
		apint = ""
	CASE "1"	'切捨て
		apstrHasu = "FLOOR"
		apint = ""
	CASE "2"	'四捨五入
		apstrHasu = "ROUND"
		apint = ",0"
	END SELECT
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆締日PA対応のためループ作成 miyagi  start
	agstrSQL = ""
	
		
	'----------------------------------------------
	'帳票表示設定を取得
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "人件費累計", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, true) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub		
	End If	
	'----------------------------------------------

	
	
	for apintidx = 0 to 1
	
		'年末セット
		if agstrDateT>left(agstrNengetu,4) & "/12/31" then
			apstrNenmatu=left(agstrNengetu,4) & "/12/31"
		else
			apstrNenmatu=agstrDateT
		end if
'検索条件絞込み対応 2001/12/11 by yamamura --s
		
		if not(cint(agintJugyoinKbn)=1 and apintidx = 0) then
			agstrSQL = agstrSQL & "SELECT '" & agstrSessionID & "','" & agstrDateTime & "',人件費累計.企業CD,人件費累計.店舗CD,人件費累計.店舗名称,人件費累計.社員CD,人件費累計.氏名,人件費累計.社員区分,人件費累計.社員区分名,"
	'		agstrSQL = agstrSQL & "SELECT 勤怠集計表明細.店舗CD,勤怠集計表明細.店舗名称,勤怠集計表明細.社員CD,勤怠集計表明細.氏名,勤怠集計表明細.社員区分,勤怠集計表明細.社員区分名,"
			agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.出勤日数 IS NULL THEN 0 ELSE 勤怠集計表明細.出勤日数 END AS 出勤日数,"
			agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.有給日数 IS NULL THEN 0 ELSE 勤怠集計表明細.有給日数 END AS 有給日数,"
			agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.欠勤日数 IS NULL THEN 0 ELSE 勤怠集計表明細.欠勤日数 END AS 欠勤日数,"
			agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.実労働時間の合計 IS NULL THEN 0 ELSE 勤怠集計表明細.実労働時間の合計 END AS 実労働時間の合計,"
			for index = 1 to TANKA_MAX
				agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.単価" & index & "時間の合計 IS NULL THEN 0 ELSE 勤怠集計表明細.単価" & index & "時間の合計 END AS 単価" & index & "時間の合計,"
			next
			agstrSQL = agstrSQL & "CASE WHEN 勤怠集計表明細.人件費 IS NULL THEN 0 ELSE 勤怠集計表明細.人件費 END AS 人件費,"
'			agstrSQL = agstrSQL & "CASE WHEN 人件費累計.人件費合計 IS NULL THEN 0 ELSE 人件費累計.人件費合計 END AS 人件費合計 "
'			agstrSQL = agstrSQL & "人件費累計.人件費合計 "
			agstrSQL = agstrSQL & "人件費合計  "
			
			'SVF化対応----------↓↓↓
			agstrSQL = agstrSQL & ",0 as 部署CD, 0 as 適用区分, 0 as 応援区分 "
			agstrSQL = agstrSQL & "," & xstrItemKigyoCD_L & " AS 企業CDL"
			agstrSQL = agstrSQL & "," & xstrItemKigyoNM_L & " AS 企業名称L"
			if right(session("ProcId"),1)="2" then 
				agstrSQL = agstrSQL & ",case when 人件費累計.企業CD=" & session("Wk_ComCd") & " then '' else "	 & xstrItemKigyoNM_R & " end AS 企業名称 "
			else
				agstrSQL = agstrSQL & "," & xstrItemKigyoNM_R  & " AS 企業名称R"
			end if				
			agstrSQL = agstrSQL & ",'" & left(agstrNengetu,4) & "年" & right(agstrNengetu,2) & "月度' as 月度"
			'SVF化対応----------↑↑↑
			
			agstrSQL = agstrSQL & " FROM "

			'人件費累計
			agstrSQL = agstrSQL & "(SELECT VM_従業員.企業CD,VM_従業員.社員CD,M_店舗.店舗CD,M_店舗.店舗名称,VM_従業員.氏名,VM_従業員.社員区分,"
	'		agstrSQL = agstrSQL & "(SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,VM_従業員.氏名,VM_従業員.社員区分,"
			agstrSQL = agstrSQL & "CASE VM_従業員.社員区分 WHEN 0 THEN '社' WHEN 1 THEN 'P' WHEN 2 THEN 'A' END as 社員区分名, "
			if agstrNengetuRuikei<>agstrNengetu then
				agstrSQL = agstrSQL	& "CASE WHEN 勤怠締集計.企業CD is null THEN "
				agstrSQL = agstrSQL	& "	Sum(CASE WHEN (B_勤怠F.年月日<VM_従業員.新単価開始日 OR VM_従業員.新単価開始日 Is Null OR VM_従業員.新単価開始日='' OR VM_従業員.新単価開始日='9999/99/99') THEN "
				agstrSQL = agstrSQL	& "	" & apstrHasu & "("		
				for index = 1 to TANKA_MAX
					if TANKA_MAX >= index then
						agstrSQL = agstrSQL	& " (VM_従業員.単価" & index & " * B_勤怠F.単価" & index & "時間) +"
					end if
				next
				agstrSQL = left(agstrSQL,cint(len(agstrSQL))-1) & "" & apint & ") ELSE "
				agstrSQL = agstrSQL	& "			" & apstrHasu & "( "		
				for index = 1 to TANKA_MAX
					if TANKA_MAX >= index then
						agstrSQL = agstrSQL	& " (VM_従業員.新単価" & index & " * B_勤怠F.単価" & index & "時間) +"
					end if
				next
				agstrSQL = left(agstrSQL,len(agstrSQL)-1) & "" & apint & ") END) ELSE "
				agstrSQL = agstrSQL	& "		CASE WHEN 勤怠締集計.年月 <> '" & agstrNengetu & "' THEN "
				agstrSQL = agstrSQL	& "		勤怠締集計.人件費累計 + "
			
				agstrSQL = agstrSQL	& "			Sum(CASE WHEN (B_勤怠F.年月日<VM_従業員.新単価開始日 OR VM_従業員.新単価開始日 Is Null OR VM_従業員.新単価開始日='' OR VM_従業員.新単価開始日='9999/99/99') THEN "
				agstrSQL = agstrSQL	& "			" & apstrHasu & "( "		
				for index = 1 to TANKA_MAX
					if TANKA_MAX >= index then
						agstrSQL = agstrSQL	& " (VM_従業員.単価" & index & " * B_勤怠F.単価" & index & "時間) +"
					end if
				next			
				agstrSQL = left(agstrSQL,len(agstrSQL)-1) & "" & apint & ") ELSE "
				agstrSQL = agstrSQL	& "			" & apstrHasu & "( "		
				for index = 1 to TANKA_MAX
					if TANKA_MAX >= index then
						agstrSQL = agstrSQL	& " (VM_従業員.新単価" & index & " * B_勤怠F.単価" & index & "時間) +"
					end if
				next			
				agstrSQL = left(agstrSQL,len(agstrSQL)-1) & "" & apint & ") END) ELSE "
				agstrSQL = agstrSQL	& "			勤怠締集計.人件費累計 "
				agstrSQL = agstrSQL	& "		END "
				agstrSQL = agstrSQL	& "END as 人件費合計 "
			else
				agstrSQL = agstrSQL & "CASE WHEN 勤怠締集計.人件費累計 IS NULL THEN 0 ELSE 勤怠締集計.人件費累計 END as 人件費合計 "
			end if
			
			'agstrSQL = agstrSQL & "FROM (B_勤怠F INNER JOIN M_店舗 ON B_勤怠F.企業CD = M_店舗.企業CD) "
			'agstrSQL = agstrSQL & "inner JOIN VM_従業員 ON "
			'agstrSQL = agstrSQL & "(B_勤怠F.社員CD = VM_従業員.社員CD) AND " 
			'agstrSQL = agstrSQL & "(B_勤怠F.店舗CD = M_店舗.店舗CD) AND "
			'agstrSQL = agstrSQL & "(M_店舗.企業CD = VM_従業員.企業CD) "
			
'			agstrSQL = agstrSQL & "FROM VM_従業員 INNER JOIN (SELECT * FROM B_勤怠F "
			agstrSQL = agstrSQL & "FROM VM_従業員 INNER JOIN (SELECT * FROM B_勤怠F "
			agstrSQL = agstrSQL & "WHERE 年月日 >= '" & agstrDateF & "' and 年月日 <= '" & apstrNenmatu & "' "
			agstrSQL = agstrSQL & "and 勤務区分<>2 AND 企業CD = " & agintKigyoCd & ") "
			agstrSQL = agstrSQL & "AS B_勤怠F ON " 
			agstrSQL = agstrSQL & " VM_従業員.企業CD = B_勤怠F.企業CD AND VM_従業員.社員CD = B_勤怠F.社員CD "
			agstrSQL = agstrSQL & "LEFT JOIN (SELECT 企業CD,社員CD,年月,人件費累計 FROM B_勤怠締集計F "
			agstrSQL = agstrSQL & "WHERE 年月 = '" & agstrNengetuRuikei & "' "
'			agstrSQL = agstrSQL & "WHERE 年月 = '" & agstrNengetuRuikei & "' AND 人件費累計 <> 0 "
			agstrSQL = agstrSQL & "AND 企業CD = " & agintKigyoCd & " "
			agstrSQL = agstrSQL & ") AS 勤怠締集計 ON "
			agstrSQL = agstrSQL & "VM_従業員.社員CD = 勤怠締集計.社員CD "
			agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON "
'			agstrSQL = agstrSQL & "(VM_従業員.店舗CD = M_店舗.店舗CD OR VM_従業員.新店舗CD = M_店舗.店舗CD) "
			agstrSQL = agstrSQL & " VM_従業員.企業CD = M_店舗.企業CD "
			
			agstrSQL = agstrSQL & "WHERE VM_従業員.企業CD = " & agintKigyoCd & "  " & apstrWhereTenpo & " "
			'agstrSQL = agstrSQL & "AND  M_店舗.店舗CD =  B_勤怠F.店舗CD "
			SELECT CASE apintidx
			case 0
				agstrSQL = agstrSQL & "and VM_従業員.社員区分=0 "
			case 1
				agstrSQL = agstrSQL & "and (VM_従業員.社員区分<>0) "
			end select
			agstrSQL = agstrSQL & "GROUP BY M_店舗.店舗CD,M_店舗.店舗名称,勤怠締集計.企業CD,勤怠締集計.人件費累計,勤怠締集計.年月,"
	'		agstrSQL = agstrSQL & "GROUP BY 勤怠締集計.企業CD,勤怠締集計.人件費累計,勤怠締集計.年月,"
			agstrSQL = agstrSQL & "VM_従業員.社員CD,VM_従業員.氏名,VM_従業員.社員区分,VM_従業員.企業CD "
			agstrSQL = agstrSQL & ") "
			agstrSQL = agstrSQL & "AS 人件費累計 INNER JOIN "

	 		'勤怠集計表明細
			agstrSQL = agstrSQL & "(SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,M_店舗.店舗CD,M_店舗.店舗名称,VM_従業員.氏名,VM_従業員.社員区分,"
			agstrSQL = agstrSQL & "CASE VM_従業員.社員区分 WHEN 0 THEN '社員' WHEN 1 THEN 'パート' WHEN 2 THEN 'アルバイト' END as 社員区分名,"
			agstrSQL = agstrSQL & "Sum(CASE B_勤怠F.勤務区分 WHEN 0 THEN 1 WHEN 1 THEN 1 ELSE 0 END) as 出勤日数,"
			agstrSQL = agstrSQL	& "Sum(CASE B_勤怠F.勤務区分 WHEN 3 THEN 1 ELSE 0 END) as 有給日数,"
			agstrSQL = agstrSQL & "Sum(CASE B_勤怠F.勤務区分 WHEN 5 THEN 1 ELSE 0 END) as 欠勤日数,"
			agstrSQL = agstrSQL	& "Sum(B_勤怠F.実労働時間) AS 実労働時間の合計, "
			for index = 1 to TANKA_MAX
				if TANKA_MAX >= index then
					agstrSQL = agstrSQL & "Sum(B_勤怠F.単価" & index & "時間) AS 単価" & index & "時間の合計,"
				else
					agstrSQL = agstrSQL & "0 AS 単価" & index & "時間の合計,"
				end if
			next
			agstrSQL = agstrSQL	& "CASE WHEN 勤怠締集計.単価1 is null THEN "
			agstrSQL = agstrSQL	& "	Sum(CASE WHEN (B_勤怠F.年月日<VM_従業員.新単価開始日 OR VM_従業員.新単価開始日 Is Null OR VM_従業員.新単価開始日='' OR VM_従業員.新単価開始日='9999/99/99') THEN "
			
			agstrSQL = agstrSQL	& "	" & apstrHasu & "("		
			for index = 1 to TANKA_MAX
				if TANKA_MAX >= index then
					agstrSQL = agstrSQL	& "	(VM_従業員.単価" & index & " * B_勤怠F.単価" & index & "時間) +"
				end if
			next			
			agstrSQL = left(agstrSQL,len(agstrSQL)-1) & "	" & apint & ") ELSE "
			agstrSQL = agstrSQL	& "	" & apstrHasu & "("
			for index = 1 to TANKA_MAX
				if TANKA_MAX >= index then
					agstrSQL = agstrSQL	& "	(VM_従業員.新単価" & index & " * B_勤怠F.単価" & index & "時間) +"
				end if
			next		
			
			agstrSQL = left(agstrSQL,len(agstrSQL)-1) & " " & apint & ") END) ELSE "
			'agstrSQL = agstrSQL	& " 勤怠締集計.人件費 "
			agstrSQL = agstrSQL	& "	Sum(CASE WHEN (B_勤怠F.年月日<勤怠締集計.新単価開始日 OR 勤怠締集計.新単価開始日 Is Null OR 勤怠締集計.新単価開始日='' OR 勤怠締集計.新単価開始日='9999/99/99') THEN "
			agstrSQL = agstrSQL	& "	" & apstrHasu & "("
			for index = 1 to TANKA_MAX
				if TANKA_MAX >= index then
					agstrSQL = agstrSQL	& "	(勤怠締集計.単価" & index & " * B_勤怠F.単価" & index & "時間) +"
				end if
			next		
			agstrSQL = left(agstrSQL,len(agstrSQL)-1) & "	" & apint & ") ELSE "
			agstrSQL = agstrSQL	& "			" & apstrHasu & "("
			for index = 1 to TANKA_MAX
				if TANKA_MAX >= index then
					agstrSQL = agstrSQL	& "(勤怠締集計.新単価" & index & " * B_勤怠F.単価" & index & "時間) +"
				end if
			next	
			agstrSQL = left(agstrSQL,len(agstrSQL)-1) & " " & apint & ")END) END "
			agstrSQL = agstrSQL & " as 人件費 "
			agstrSQL = agstrSQL & "FROM (B_勤怠F INNER JOIN M_店舗 ON B_勤怠F.企業CD = M_店舗.企業CD) "
			agstrSQL = agstrSQL & "inner JOIN VM_従業員 ON "
			agstrSQL = agstrSQL & "(B_勤怠F.社員CD = VM_従業員.社員CD) AND " 
			agstrSQL = agstrSQL & "(B_勤怠F.店舗CD = M_店舗.店舗CD) AND "
			agstrSQL = agstrSQL & "(M_店舗.企業CD = VM_従業員.企業CD) "
			agstrSQL = agstrSQL & "LEFT JOIN (SELECT * FROM B_勤怠締集計F "
			agstrSQL = agstrSQL & "WHERE 年月 = '" & agstrNengetu & "') AS 勤怠締集計 ON "
			agstrSQL = agstrSQL & "B_勤怠F.企業CD = 勤怠締集計.企業CD AND B_勤怠F.社員CD = 勤怠締集計.社員CD "
			agstrSQL = agstrSQL & "WHERE B_勤怠F.企業CD = " & agintKigyoCd & " " & apstrWhereTenpo & " "
			agstrSQL = agstrSQL & "and B_勤怠F.年月日 >= '" & agstrDateF & "' and B_勤怠F.年月日 <= '" & agstrDateT & "' "
			SELECT CASE apintidx
			case 0
				agstrSQL = agstrSQL & "and VM_従業員.社員区分=0 "
			case 1
				agstrSQL = agstrSQL & "and VM_従業員.社員区分<>0 "
			end select
			agstrSQL = agstrSQL & "GROUP BY B_勤怠F.企業CD,M_店舗.店舗CD,M_店舗.店舗名称,勤怠締集計.単価1,勤怠締集計.人件費,"
			agstrSQL = agstrSQL & "B_勤怠F.社員CD,VM_従業員.氏名,VM_従業員.社員区分 "
			agstrSQL = agstrSQL & ") "
			agstrSQL = agstrSQL & "AS 勤怠集計表明細 ON "
		
			agstrSQL = agstrSQL	& "(人件費累計.企業CD = 勤怠集計表明細.企業CD) AND "
			'agstrSQL = agstrSQL	& "(人件費累計.社員CD = 勤怠集計表明細.社員CD) "
			agstrSQL = agstrSQL	& "(人件費累計.社員CD = 勤怠集計表明細.社員CD) AND "
			agstrSQL = agstrSQL	& "(人件費累計.店舗CD = 勤怠集計表明細.店舗CD) "
		end if
'		Response.Write "" & agstrSQL & ""
'		Response.End
		
		'SVF化対応----------↓↓↓
'		agstrSQL = " INSERT INTO WB_勤怠集計表_従業員 (" & _
'				   "		SESSIONID,作成日時,企業CD,店舗CD,店舗名称,社員CD,氏名,社員区分,社員区分名," & _
'				   "        出勤日数,有給日数,欠勤日数,実労働時間の合計,単価1時間の合計," & _
'				   "        単価2時間の合計,単価3時間の合計,単価4時間の合計,人件費,人件費合計)" & agstrSQL
				   
		
		agstrSQL = " INSERT INTO SVB_勤怠集計表_従業員 (" & _
				   "		SESSIONID,作成日時,企業CD,店舗CD,店舗名称,社員CD,氏名,社員区分,社員区分名," & _
				   "        出勤日数,有休日数,欠勤日数,実労働時間,単価1時間," & _
				   "        単価2時間,単価3時間,単価4時間,人件費,人件費累計," & _
				   "        部署CD,適用区分,応援区分,企業CDL,企業名称L,企業名称R,月度)" & agstrSQL
				   
		agstrSQL = agstrSQL	& xstrJoinSql			   
	
		'SVF化対応----------↑↑↑

		xCnt=0
		if not(cint(agintJugyoinKbn)=1 and apintidx = 0) then
			if not(afExe(agstrSQL,xCnt)) then
				exit sub
			end if
			xFullCnt=xCnt + xFullCnt
		end if
				
		if cint(agintJugyoinKbn)=0 then
			exit for
		end if
		
		if apintidx = 0 then
			agstrSQL = ""
			'PAの開始日・終了日セット
			agstrDateF = agstrDateFPA	
			agstrDateT = agstrDateTPA
			agstrNengetuRuikei = agstrNengetu
			apstrKeisanStr = left(agstrNengetu,4) & "/01/01"
			if apintPAFlg = 2 then	'PAにおいて,勤怠締集計Fの近似値しか存在しない場合
				agstrNengetuRuikei = apstrKensaku(0,0)	
				apstrKeisanStr =  format(dateadd("d",1,apstrDateT),"yyyy/mm/dd")
			end if
		end if
'検索条件絞込み対応 2001/12/11 by yamamura --e


		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆
	
	next
	
	if xFullCnt=0 then
		call asMsgHTML("検索データはありませんでした","")
		
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(true,agstrDateTime)
		end if		
	else
		'call afOpenRpt
		'SVR化対応
		call afReportHTML
	end if
'	agstrSQL = agstrSQL & "ORDER BY 勤怠集計表明細.店舗CD, 勤怠集計表明細.社員区分"

'	if agintSort = 0 then
'		agstrSQL = agstrSQL & "ORDER BY 人件費累計.店舗CD,人件費累計.社員区分,人件費累計.社員CD"
'	else
'		agstrSQL = agstrSQL & "ORDER BY 人件費累計.店舗CD,人件費累計.社員CD,人件費累計.社員区分"
'	end if
'		Response.Write agstrSQL
'		Response.End

'	call afOpenRpt
		   
	'検索データの取得
'	select case cfMkArraySearchData(agstrSQL,agvalTblCnt,agvalTblData,True)
'	case SQL_NG
	'エラー
'		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
'	case SQL_DATA_NONE
	'検索データ無し
'		call asMsgHTML("検索データはありませんでした","")
'	case SQL_SUCCESS
	'検索データあり
'		call afOpenRpt
'	end select


end sub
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
'*  更新履歴　:  2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票データ抽出用SQL
	xSql = "SELECT SVB_勤怠集計表_従業員.* "
	xSql = xSql & ",right('0000000'+convert(varchar,SVB_勤怠集計表_従業員.企業CD),8)+"
	xSql = xSql & " right('0000'+convert(varchar,SVB_勤怠集計表_従業員.店舗CD),4) "
	xSql = xSql & " as 改ページキー "
	xSql = xSql & " FROM SVB_勤怠集計表_従業員 "

	xSql = xSql & "WHERE SVB_勤怠集計表_従業員.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " order by case when SVB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " then 0 else SVB_勤怠集計表_従業員.企業CD end"
	if agintSort = 0 then
		xSql = xSql & ",店舗CD,社員区分,社員CD"
	else
		xSql = xSql & ",店舗CD,社員CD"
	end if
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbro040.xml"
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


	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(true,agstrDateTime)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	CommandRedrawOK();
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
function afExe(pSql,pCnt)
'************************************************************************
'*  関数名　　: sub afExe() 
'*  版数　　　: 001
'*  機能概要　: SQL実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/09 Ver 001 版数を001とする  by 山村
'************************************************************************

	on error resume next

	'データベース接続
	call cfConnectDatabase
	objConn.CommandTimeout = SQL_TIMEOUT
	objConn.execute pSql,pCnt
	
	if err<>0 then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		call csOutputLogTxt(err.number, "afExe(crw.asp):" & err.Description & "【SQL】" & pSql, "Error",SESSION("PROCID"))
		afExe = false
	else
		afExe =true
	end if
		
	'データベース接続解除
	call cfCloseDatabase

end function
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
'''*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'''************************************************************************
''
''
''	'①データベース接続
''	call cfConnectDatabase
''
''	'②レポート表示
''	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
''	'★★★★ここから★★★★★
''
''	Set rptServer = CreateObject(AR_GBR040 & ".ReportServer")
''			
''	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
''
''	rptServer.Report = cint(RPT_GBR040)
''
''	rptServer.EnhancedLogging=False
''	rptServer.RptPath = RPT_OUTPUT_PATH
''	
''	agstrSQL = " SELECT * FROM WB_勤怠集計表_従業員 WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrDateTime & "'"
''	if agintSort = 0 then
''		agstrSQL = agstrSQL & "ORDER BY 店舗CD,社員区分,社員CD"
''	else
''		agstrSQL = agstrSQL & "ORDER BY 店舗CD,社員CD"
''	end if
''	rptServer.SQL = agstrSQL
''
''	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
''	rptServer.PagePtn = Request("hidPage")
''	rptServer.DatePtn = Request("hidDate")
''	rptServer.timePtn = Request("hidTime")
''
''	rptServer.gbr040_KigyoCd = agintKigyoCd
''	rptServer.gbr040_KigyoNm = Session("wk_ComName")
''	rptServer.gbr040_Nengetu = left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度"
''	rptServer.gbr040_Hasu    = aglngHasu
''
''	'レポートを作成します。
''	bRunSuccess = rptServer.RunReport()
''
''	fName = rptServer.FileName
''				
''	If  bRunSuccess  Then ' 成功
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
'*  機能概要　: 締め日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'*         　: 2001/10/31 Ver 002 版数を001とする  by 宮城  PA締日対応
'************************************************************************
Dim apstrSql
Dim apintRecCnt

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,金額計算端数,締日PA,月度ﾌﾗｸﾞPA " _
			 & "FROM M_勤怠基本 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,True)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がafGetShimebi","時間をおいて再度実行してください")
		call csOutputLogTxt(err.number, "afExe(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("締日が設定されていません","")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			call asMsgHTML("締日が設定されていません","")
			exit function
		end if
	end select

	'端数処理
	aglngHasu = agstrShimebi(2,0)


	'月末日
'	if (agintShimebi="99") then
'		agintShimebi = cfGetLastDate(agstrNengetu & "/01")
'		agstrDateF = agstrNengetu & "/01"
'	else
'		agintShimebi = agstrNengetu & "/" & right("00" & agintShimebi,2)
'		agstrDateF = dateadd("m",-1,agintShimebi)
'		agstrDateF = dateadd("d",1,agstrDateF)
'	end if

'	if (agintShimebi <= agstrSysDate) then
'		agstrDateT = agintShimebi
'	else
'		agstrDateT = agstrSysDate
'	end if
	
	call csGetGetudoDate(agstrNengetu,agstrShimebi(0,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
	
	'PAの開始日・終了日取得 2001/10/31 宮城
	call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(4,0),agstrDateFPA,agstrDateTPA)
	
	
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	afGetShimebi = true
	
	
End function
%>


<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	%>
	<body onload="CommandRedrawOK()">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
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

