<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

'************************************************************************
'*  ファイル名　  : keisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/20 Ver 001 版数を001とする  by ﾐﾔｷﾞ
'*  　　　　	  : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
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
</head>

<%

	Dim xSQL
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
	Dim agstrSyainCd            '社員ＣＤ	
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrNengetu			'引継年月
	Dim agstrNengetuTo			'引継年月To
	Dim agstrNengetuFrom		'引継年月From
	Dim agstrNengetuToPA		'引継年月To
	Dim agstrNengetuFromPA		'引継年月From
	Dim aglngTenpoCd            '引継店舗CD
	Dim aglngGetuFlg            '月度フラグ
	Dim agstrShimebi			'締日
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	dim search
	Dim aglngHasu				'端数処理
	Dim apstrHasu
	Dim apint 
	Dim agintJugyoinKbn			'社員区分
	
	Dim agintTenpoKbn			'引継店舗区分
	Dim agintKintaiSyuseiKbn	'勤怠修正区分
	Dim agGatudo
	Dim agGatudoPA
	Dim apSyainKbn
	Dim apstrShimebiPA
	Dim apintFlgPA
	
	Dim apstrAllTankaJikan()
	Dim apstrTankaJikan(4)
	Dim aparyTimeRec(99,0)
	Dim agintTimeTable(95, 5)
	Dim aparyWorkTime(8)       '計算時間(0:実働時間,1:単価1時間,2:単価2時間,3:単価3時間,4:単価4時間,5:休憩1時間,6:休憩2時間,7:休憩3時間,8:応援時間)
	Dim aperrFlg

	Dim xWork_KaisyaCD
	Dim xWork_KaisyaCDL
	Dim xWork_KaisyaNmL
	Dim xWork_KaisyaNmR	
	Dim xWork_SyainCd
	Dim xWork_SyainNm
	Dim xWork_Date
	Dim xWork_Date_Fr
	Dim xWork_Date_To
	Dim xWork_TenpCd
	Dim xWork_TenpNm
	Dim xWork_SyainKbn
	Dim xWork_SyainKbnNm	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'******引継データセット******
	'SESSIONID
	agstrSessionID = Session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	
	'引継店舗CD
	if request("selTenpo") = "NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	'社員CD
	if (request("txtSyainCd") = null or request("txtSyainCd") = "") then
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	
	agintTenpoKbn = request("hidTenpoKbn")
	agintKintaiSyuseiKbn = request("hidKintaiKbn")
	
	search = request("selSearch")
	agintJugyoinKbn	= request("cbxJugyoin")

	'データベース接続
	call cfConnectDatabase	
	
	'操作監視履歴
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if	
	
	'社員の存在チェック
	if agintTenpoKbn = 0 and agintKintaiSyuseiKbn = 1 and agstrSyainCd <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD = " & aglngKigyoCD  & " AND 社員CD = " & agstrSyainCd
		call cfGetSearchData(xSQL,apSyainKbn,false)
		if apSyainKbn <> "" then
			if cint(apSyainKbn) = 0 then
				call asErrorHTML(4)
				exit sub
			end if
		end if
	end if

	'締日の存在チェック
	xstr = "select 締日,締日PA,日付切替時刻,月度ﾌﾗｸﾞ,金額計算端数,月度ﾌﾗｸﾞPA from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	aglngGetuFlg = objrs("月度ﾌﾗｸﾞ")
	agstrShimebi = objrs("締日")
	aglngHasu = objrs("金額計算端数")
	apstrShimebiPA = objrs("締日PA")
	apintFlgPA = objrs("月度ﾌﾗｸﾞPA")
	objRs.close
	call csGetGetudo(agstrNengetu,agstrShimebi,aglngGetuFlg,agGatudo)
	call csGetGetudo(agstrNengetu,apstrShimebiPA,apintFlgPA,agGatudoPA)
	'call csGetGetudoDate(agstrNengetu,agstrShimebi,aglngGetuFlg,agstrNengetuFrom,agstrNengetuTo)
	
	'勤怠基本存在チェック
	xstr = "select * from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	objRs.close
	
		
	
	select case search
	case 1		'従業員
		'レポート表示
		'call asOpenRpt
		
		'ワーク登録
		if afWorkInsertSyain <> SQL_SUCCESS then
			exit sub
		end if		
		
		'レポート表示（SVF使用）
		call afReportHTMLSyain
		
		
	case 0		'年月日
		'レポート表示
		'call asOpenRptDay
		
		'ワーク登録
		if afWorkInsertDay <> SQL_SUCCESS then
			exit sub
		end if
	
		'レポート表示（SVF使用）
		call afReportHTMLDay
	end select
end sub
%>

<%
function afWorkInsertDay()
'************************************************************************
'*  関数名      : afWorkInsertDay
'*  版数        : 001
'*  機能概要    : データ抽出(日別)
'*  引数        : 無し
'*  戻り値      : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考        :
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする  by nishimura
'*              : 2006/06/02 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*              : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt1
	Dim xCnt2
	Dim xCnt3
	Dim xCnt
	Dim xIdx
	Dim aplngCnt
	Dim apstrTemp()
	Dim xnotTankaCnt
	
	Dim xOenData()
	Dim xOenCnt
	Dim xOenIdx
	Dim xOenJinkenhi
	
	
	afWorkInsertDay = SQL_NG

	On Error Resume Next
	
		
	agstrNengetu = Request("selYear") & "/" & Request("selMonth") & "/" & Request("SelDay")

	call csGetGetudo(agstrNengetu,agstrShimebi,aglngGetuFlg,agGatudo)
	call csGetGetudo(agstrNengetu,apstrShimebiPA,apintFlgPA,agGatudoPA)
	
    xStr = "execute PB_時間帯 " & aglngKigyoCd & ",'" & agstrNengetu & "',0,',M_企業勤務ﾊﾟﾀｰﾝ.開始時間'"
    select case cfMkArraySearchData(xStr,aplngCnt,apstrAllTankaJikan,false)
	Case SQL_NG
		call asErrorHTML(2)
	    exit function
	end select	
	
	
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
	
	'--------------------------------------------------------------------
	'①B_勤怠Fから対象日データを抽出しワークに挿入(勤務実績)
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD] "
	xSql = xSql & ", [社員CD],[社員CD表示], [氏名], [ｶﾅ氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2],[店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [休憩1開始時間], [休憩1終了時間]"
	xSql = xSql & ", [休憩2開始時間], [休憩2終了時間]"
	xSql = xSql & ", [休憩3開始時間], [休憩3終了時間]"
	xSql = xSql & ", [実労働時間]"
	xSql = xSql & ", [単価1時間], [単価2時間], [単価3時間], [単価4時間]"
	xSql = xSql & ", [休憩時間]"
	xSql = xSql & ", [人件費]"
	xSql = xSql & ", [応援開始時間]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "0 AS OEN_KBN,"
	xSql = xSql & "B_勤怠F.企業CD AS 企業CD, "
	xSql = xSql & "B_勤怠F.社員CD AS 社員CD, B_勤怠F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名, M_社員.ｶﾅ氏名, "
	xSql = xSql & "B_勤怠F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_勤怠F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_勤怠F.年月日),1) AS 曜日,"
	
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD1,M_店舗.店舗名称 AS 店舗名称1,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,'','',"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社員' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'パート' ELSE 'アルバイト' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE '忌引'"
	xSql = xSql & " END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	xSql = xSql & ",B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間"
	xSql = xSql & ",B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間"
	xSql = xSql & ",B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間"
	xSql = xSql & ",B_勤怠F.実労働時間 AS 実労働時間"

	'単価1～4
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & ",B_勤怠F.単価" & xIdx & "時間 "
	next
	
	xSql = xSql & ", B_勤怠F.休憩1時間 + B_勤怠F.休憩2時間 + B_勤怠F.休憩3時間 AS 休憩時間"

	'人件費"
	xSql = xSql & ",CASE WHEN 勤怠締集計.単価1 is null THEN "
	xSql = xSql & "	 CASE WHEN (B_勤怠F.年月日<M_社員.新単価開始日 OR M_社員.新単価開始日 Is Null OR M_社員.新単価開始日='' OR M_社員.新単価開始日='9999/99/99') THEN "			
	xSql = xSql & "	" & apstrHasu & "("		
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(M_社員.単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next			
	xSql = left(xSql,len(xSql)-1) & "	" & apint & ") ELSE "
	xSql = xSql & "	" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(M_社員.新単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next		
	xSql = left(xSql,len(xSql)-1) & " " & apint & ") END "
	xSql = xSql & " ELSE"
	xSql = xSql & "	 CASE WHEN (B_勤怠F.年月日<勤怠締集計.新単価開始日 OR 勤怠締集計.新単価開始日 Is Null OR 勤怠締集計.新単価開始日='' OR 勤怠締集計.新単価開始日='9999/99/99') THEN "
	xSql = xSql & "	" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(勤怠締集計.単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next		
	xSql = left(xSql,len(xSql)-1) & "	" & apint & ") ELSE "
	xSql = xSql & "			" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "(勤怠締集計.新単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next	
	xSql = left(xSql,len(xSql)-1) & " " & apint & ")END END "
	xSql = xSql & " as 人件費 "

	xSql = xSql & ",'00:00' "
	xSql = xSql & " "
	xSql = xSql & "FROM B_勤怠F"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON  B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & " "	
	xSql = xSql & "LEFT JOIN B_勤怠締集計F AS 勤怠締集計"
	xSql = xSql & " ON  B_勤怠F.企業CD = 勤怠締集計.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = 勤怠締集計.社員CD"
	xSql = xSql & " AND 勤怠締集計.年月 = case when M_社員.社員区分=0 then '" & agGatudo & "' else '" & agGatudoPA & "' end"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_店舗"
	xSql = xSql & " ON   B_勤怠F.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND  B_勤怠F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " "
	xSql = xSql & "WHERE B_勤怠F.企業CD = " & aglngKigyoCd
	xSql = xSql & "  AND B_勤怠F.年月日='" & agstrNengetu & "'"
	xSql = xSql & "  AND B_勤怠F.勤務区分<>2"
			
	if agstrSyainCd <> "" then
		xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xSql = xSql  & " AND B_勤怠F.店舗CD = " & aglngTenpoCd
	end if
	if agintJugyoinKbn = 0 then
		xSql = xSql  & " AND M_社員.社員区分 = 0"
	elseif agintJugyoinKbn = 1 then
		xSql = xSql  & " AND M_社員.社員区分 <> 0"
	end if
    
	objConn.execute xSql,xCnt1
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkInsertDay(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(2)
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	'--------------------------------------------------------------------
	'②B_応援Fから対象日データを抽出しワークに挿入(応援者[入])　※基本データを一括登録
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD]"
	xSql = xSql & ", [社員CD], [社員CD表示], [氏名], [ｶﾅ氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2], [店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [応援開始時間], [応援終了時間]"
	xSql = xSql & ", [応援時間]"
	xSql = xSql & ", [応援単価1時間], [応援単価2時間], [応援単価3時間], [応援単価4時間]"
	xSql = xSql & ", [応援人件費]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "1 AS OEN_KBN,"
	xSql = xSql & "B_応援F.企業CD AS 企業CD,"
	xSql = xSql & "B_応援F.社員CD AS 社員CD, B_応援F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名, M_社員.ｶﾅ氏名, "
	xSql = xSql & "B_応援F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_応援F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_応援F.年月日),1) AS 曜日,"
	xSql = xSql & "B_応援F.店舗CD AS 店舗CD1,M_店舗1.店舗名称 AS 店舗名称1,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,B_勤怠F.店舗CD AS 店舗CD2表示,': '+M_店舗2.店舗名称 AS 店舗名称2,"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社員' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'パート' ELSE 'アルバイト' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE '忌引'"
	xSql = xSql & " END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	'応援開始時間がｾｯﾄされていない場合、ﾀﾞﾐｰKeyをｾｯﾄ
	xSql = xSql & ",ISNULL(B_応援F.応援開始時間,'  :  ') AS 応援開始時間"
	xSql = xSql & ",B_応援F.応援終了時間"
	xSql = xSql & ",B_応援F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ",B_応援F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 
	xSql = xSql & ",B_応援F.人件費 "
	xSql = xSql & " "
	xSql = xSql & "FROM ((M_企業"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN B_応援F"
	xSql = xSql & " ON M_企業.企業CD = B_応援F.企業CD)"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗1"
	xSql = xSql & " ON (B_応援F.企業CD = M_店舗1.企業CD)"
	xSql = xSql & " AND (B_応援F.店舗CD = M_店舗1.店舗CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠F"
	xSql = xSql & " ON ((B_応援F.企業CD = B_勤怠F.企業CD)"
	xSql = xSql & " AND (B_応援F.年月日 = B_勤怠F.年月日)"
	xSql = xSql & " AND (B_応援F.社員CD = B_勤怠F.社員CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗2"
	xSql = xSql & " ON (B_勤怠F.企業CD = M_店舗2.企業CD)"
	xSql = xSql & " AND (B_勤怠F.店舗CD = M_店舗2.店舗CD)"
	
	xSql = xSql & "WHERE (B_応援F.企業CD = " & aglngKigyoCd  & ")"
	xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"
	if agstrSyainCd <> "" then
		xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xSql = xSql  & " AND B_応援F.店舗CD = " & aglngTenpoCd
	end if
	if agintJugyoinKbn = 0 then
		xSql = xSql  & " AND M_社員.社員区分 = 0"
	elseif agintJugyoinKbn = 1 then
		xSql = xSql  & " AND M_社員.社員区分 <> 0"
	end if
  
	objConn.execute xSql,xCnt2
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkInsertDay(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(2)
		exit Function
	end if	
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'--------------------------------------------------------------------
	'③B_応援Fから対象日データを抽出しワークに挿入(応援者[出])
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD]"
	xSql = xSql & ", [社員CD], [社員CD表示], [氏名], [ｶﾅ氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2], [店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [応援開始時間], [応援終了時間]"
	xSql = xSql & ", [応援時間]"
	xSql = xSql & ", [応援単価1時間], [応援単価2時間], [応援単価3時間], [応援単価4時間]"
	xSql = xSql & ", [応援残業時間], [応援人件費]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "2 AS OEN_KBN,"
	xSql = xSql & "B_応援F.企業CD AS 企業CD,"
	xSql = xSql & "B_応援F.社員CD AS 社員CD, B_応援F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名, M_社員.ｶﾅ氏名,"
	xSql = xSql & "B_応援F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_応援F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_応援F.年月日),1) AS 曜日,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,M_店舗2.店舗名称 AS 店舗名称2,"
	xSql = xSql & "B_応援F.店舗CD AS 店舗CD2,B_応援F.店舗CD AS 店舗CD2表示,': '+M_店舗1.店舗名称 AS 店舗名称2,"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社員' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'パート' ELSE 'アルバイト' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE '忌引'"
	xSql = xSql & " END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	'応援開始時間がｾｯﾄされていない場合、ﾀﾞﾐｰKeyをｾｯﾄ
	xSql = xSql & ",ISNULL(B_応援F.応援開始時間,'  :  ') AS 応援開始時間"
	xSql = xSql & ",B_応援F.応援終了時間"
	xSql = xSql & ",B_応援F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ",B_応援F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 
	xSql = xSql & ",B_応援F.残業時間 AS 残業時間"
	xSql = xSql & ",B_応援F.人件費 "
	
	xSql = xSql & " "
	xSql = xSql & "FROM ((M_企業"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN B_応援F"
	xSql = xSql & " ON M_企業.企業CD = B_応援F.企業CD)"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗1"
	xSql = xSql & " ON (B_応援F.企業CD = M_店舗1.企業CD)"
	xSql = xSql & " AND (B_応援F.店舗CD = M_店舗1.店舗CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠F"
	xSql = xSql & " ON ((B_応援F.企業CD = B_勤怠F.企業CD)"
	xSql = xSql & " AND (B_応援F.年月日 = B_勤怠F.年月日)"
	xSql = xSql & " AND (B_応援F.社員CD = B_勤怠F.社員CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗2"
	xSql = xSql & " ON (B_勤怠F.企業CD = M_店舗2.企業CD)"
	xSql = xSql & " AND (B_勤怠F.店舗CD = M_店舗2.店舗CD)"
	xSql = xSql & " "
	
	xSql = xSql & " WHERE (B_応援F.企業CD = " & aglngKigyoCd  & ")"
	xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"				
	if agstrSyainCd <> "" then
		xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xSql = xSql  & " AND B_勤怠F.店舗CD = " & aglngTenpoCd
	end if
	if agintJugyoinKbn = 0 then
		xSql = xSql  & " AND M_社員.社員区分 = 0"
	elseif agintJugyoinKbn = 1 then
		xSql = xSql  & " AND M_社員.社員区分 <> 0"
	end if
    
	objConn.execute xSql,xCnt3
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkInsertDay(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(2)
		exit Function
	end if		

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'対象データ無し
	if xCnt1 + xCnt2 + xCnt3 = 0 then
		call asErrorHTML(1)
		afWorkInsertDay = SQL_DATA_NONE
		exit Function
	end if	
	
	'社員CD指定時→画面に氏名を表示
	if agstrSyainCd <> "" then
	
		xSQL = "SELECT 氏名 FROM M_社員 WHERE 企業CD = " & aglngKigyoCD  & " AND 社員CD = " & agstrSyainCd
		call cfGetSearchData(xSQL,SyainNM,false)	
	%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "<%=SyainNM%>";
		//-->
		</script>
	<%
	end if

	'--------------------------------------------------------------------
	'④応援データがある場合のみ、応援時間、応援単価1～4、応援人件費の更新
	'--------------------------------------------------------------------
	if xCnt2 + xCnt3  > 0 then 
	    
		'応援(入)データ取得
		xSql = "SELECT B_勤怠F.店舗CD"
		'単価1～4
		for xIdx = 1 to TANKA_MAX
			xSql = xSql & ",CASE WHEN 勤怠締集計.単価1 is null "
			xSql = xSql & " THEN"
			xSql = xSql & "	 CASE WHEN (B_勤怠F.年月日<M_社員.新単価開始日 OR M_社員.新単価開始日 Is Null OR M_社員.新単価開始日='' OR M_社員.新単価開始日='9999/99/99')"
			xSql = xSql & "		THEN M_社員.単価" & xIdx & " ELSE M_社員.新単価" & xIdx & " END "
			xSql = xSql & " ELSE"
			xSql = xSql & "  CASE WHEN (B_勤怠F.年月日<勤怠締集計.新単価開始日 OR 勤怠締集計.新単価開始日 Is Null OR 勤怠締集計.新単価開始日='' OR 勤怠締集計.新単価開始日='9999/99/99')"
			xSql = xSql & "		THEN 勤怠締集計.単価" & xIdx & " ELSE 勤怠締集計.新単価" & xIdx & " END "
			xSql = xSql & " END"
			xSql = xSql & " as 単価" & xIdx & " "
		next  
		for xIdx = 1 to 3 
			xSql = xSql & ",B_勤怠F.休憩" & xIdx & "開始時間"
			xSql = xSql & ",B_勤怠F.休憩" & xIdx & "終了時間"
		next 
		xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間,応援開始時間,応援終了時間 "
		xSql = xSql & ",SVB_勤怠一覧表.社員CD,SVB_勤怠一覧表.店舗CD1,SVB_勤怠一覧表.店舗CD2,SVB_勤怠一覧表.応援ﾌﾗｸﾞ "
		
		xSql = xSql & "FROM SVB_勤怠一覧表"
		xSql = xSql & " " 
		xSql = xSql & "LEFT JOIN B_勤怠F"
		xSql = xSql & " ON  SVB_勤怠一覧表.企業CD = B_勤怠F.企業CD"
		xSql = xSql & " AND SVB_勤怠一覧表.年月日 = B_勤怠F.年月日"
		xSql = xSql & " AND SVB_勤怠一覧表.社員CD = B_勤怠F.社員CD"
		xSql = xSql & " "
		xSql = xSql & "INNER JOIN M_社員"
		xSql = xSql & " ON  B_勤怠F.社員CD = M_社員.社員CD"
		xSql = xSql & " AND B_勤怠F.企業CD = M_社員.企業CD"
		xSql = xSql & " "	
		xSql = xSql & "LEFT JOIN B_勤怠締集計F AS 勤怠締集計"
		xSql = xSql & " ON  B_勤怠F.企業CD = 勤怠締集計.企業CD"
		xSql = xSql & " AND B_勤怠F.社員CD = 勤怠締集計.社員CD"
		xSql = xSql & " AND 勤怠締集計.年月 = case when M_社員.社員区分=0 then '" & agGatudo & "' else '" & agGatudoPA & "' end"
		xSql = xSql & " "		
		xSql = xSql & "WHERE SVB_勤怠一覧表.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "  AND SVB_勤怠一覧表.作成日時 = '" & agstrSystemDate & "'"	
		xSql = xSql & "  AND SVB_勤怠一覧表.応援ﾌﾗｸﾞ in (1,2)"

		select case cfMkArraySearchData(xSql,xOenCnt,xOenData,false)
		Case SQL_NG
			call asErrorHTML(2)
		    exit function
		end select    
    
		for xOenIdx = 0 to xOenCnt-1
		
			'配列から対象開始時間取得
			xnotTankaCnt = 0
			For xIdx = 1 To TANKA_MAX
			    If asGetStartTime(xOenData(0,xOenIdx), xIdx) = False Then xnotTankaCnt = xnotTankaCnt + 1
			Next
    
			'企業勤務パターンがない時は24時間単価1で計算する
			If xnotTankaCnt = TANKA_MAX Then
			    apstrTankaJikan(1) = "0000"
			End If		
			
			aparyTimeRec(14, 0) = xOenData(5,xOenIdx)
			aparyTimeRec(15, 0) = xOenData(6,xOenIdx)
			aparyTimeRec(16, 0) = xOenData(7,xOenIdx)
			aparyTimeRec(17, 0) = xOenData(8,xOenIdx)
			aparyTimeRec(18, 0) = xOenData(9,xOenIdx)
			aparyTimeRec(19, 0) = xOenData(10,xOenIdx)
			aparyTimeRec(13, 0) = xOenData(11,xOenIdx)
			aparyTimeRec(20, 0) = xOenData(12,xOenIdx)
			aparyTimeRec(21, 0) = xOenData(13,xOenIdx)
			aparyTimeRec(22, 0) = xOenData(14,xOenIdx)	
	
			'各時間計算(0:実働時間,1:単価1時間,2:単価2時間,3:単価3時間,4:単価4時間,5:休憩1時間,6:休憩2時間,7:休憩3時間,8:応援時間)
			Call asTimeKeisan

			'人件費計算
			xOenJinkenhi=0
			for xIdx = 1 to TANKA_MAX
				xOenJinkenhi = xOenJinkenhi + (ccur(aparyWorkTime(xIdx)) * ccur(xOenData(xIdx,xOenIdx)))
			next
	
			xSql = "UPDATE SVB_勤怠一覧表 set "
			xSql = xSql & " [応援時間]= " & aparyWorkTime(8)
			for xIdx = 1 to TANKA_MAX
				xSql = xSql & ", [応援単価" & xIdx & "時間]= " & aparyWorkTime(xIdx)
			next
			xSql = xSql & ", [応援人件費]=" & round(xOenJinkenhi,0)
			xSql = xSql & ", [ｴﾗｰ]='" & aperrFlg & "'"
			xSql = xSql & " WHERE SVB_勤怠一覧表.SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "   AND SVB_勤怠一覧表.作成日時 = '" & agstrSystemDate & "'"	
			xSql = xSql & "   AND SVB_勤怠一覧表.企業CD = " & aglngKigyoCd
			xSql = xSql & "   AND SVB_勤怠一覧表.社員CD = " & xOenData(15,xOenIdx)
			xSql = xSql & "   AND SVB_勤怠一覧表.店舗CD1 =" & xOenData(16,xOenIdx)
			xSql = xSql & "   AND SVB_勤怠一覧表.店舗CD2 =" & xOenData(17,xOenIdx)
			xSql = xSql & "   AND SVB_勤怠一覧表.応援ﾌﾗｸﾞ=" & xOenData(18,xOenIdx)
			
			objConn.execute xSql,xCnt
	
			if err<>0 then
				call csOutputLogTxt(err.number, "afWorkInsertDay(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				call asErrorHTML(2)
				exit Function
			end if				

		next
	
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'----------------------------------------------
	'⑤帳票表示設定を取得
	'----------------------------------------------
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	
	
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_店舗計", "企業CD", "店舗CD1" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afUpdWK5(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'--------------------------------------------------------------------
	'⑥店舗毎の合計ﾃﾞｰﾀと、企業表示情報をUPDATE
	'--------------------------------------------------------------------
	xSql = "UPDATE SVB_勤怠一覧表 set "
	xSql = xSql & " 勤怠時間店舗計=isnull(勤怠時間,0)"
	xSql = xSql & ",応援入時間店舗計=isnull(応援入時間,0)"
	xSql = xSql & ",応援出時間店舗計=isnull(応援出時間,0)"
	xSql = xSql & ",実働時間店舗計=isnull(勤怠時間,0)+isnull(応援入時間,0)-isnull(応援出時間,0)"
	xSql = xSql & ",勤怠人件費店舗計=isnull(勤怠人件費,0)"
	xSql = xSql & ",応援入人件費店舗計=isnull(応援入人件費,0)"
	xSql = xSql & ",応援出人件費店舗計=isnull(応援出人件費,0)"
	xSql = xSql & ",実働人件費店舗計=isnull(勤怠人件費,0)+isnull(応援入人件費,0)-isnull(応援出人件費,0)"

	xSql = xSql & ",企業CDL=" & xstrItemKigyoCD_L 
	xSql = xSql & ",企業名称L=" & xstrItemKigyoNM_L
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when WK_店舗計.企業CD = " & session("Wk_ComCd") & " then '' else " & xstrItemKigyoNM_R & " end"
	else
		xSql = xSql & ",企業名称R=" & xstrItemKigyoNM_R
	end if	
	xSql = xSql & ",店舗名称1=" & xstrItemTenpoNM
	xSql = xSql & " "
	xSql = xSql & "from ("
	xSql = xSql & "   select 企業CD,店舗CD1,"
	xSql = xSql & "   sum(実労働時間) as 勤怠時間,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=1 then 応援時間 else 0 end) as 応援入時間,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=2 then 応援時間 else 0 end) as 応援出時間,"
	xSql = xSql & "   sum(人件費) as 勤怠人件費,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=1 then 応援人件費 else 0 end) as 応援入人件費,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=2 then 応援人件費 else 0 end) as 応援出人件費 "
	xSql = xSql & "   from SVB_勤怠一覧表 "
	xSql = xSql & "   WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "     AND 作成日時 = '" & agstrSystemDate & "'"	
	xSql = xSql & "   group by 企業CD,店舗CD1 "
	xSql = xSql & ") WK_店舗計 "
	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND 作成日時 = '" & agstrSystemDate & "'"	
	xSql = xSql & "  AND SVB_勤怠一覧表.企業CD=WK_店舗計.企業CD"
	xSql = xSql & "  AND SVB_勤怠一覧表.店舗CD1=WK_店舗計.店舗CD1"
	
	objConn.execute xSql,xCnt
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkInsertDay(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(2)
		exit Function
	end if	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	afWorkInsertDay = SQL_SUCCESS
	
end function

Private Function asGetStartTime(xTenpo, xTanka)
'************************************************************************
'*  関数名      : asGetStartTime
'*  版数        : 001
'*  機能概要    : 配列から対象開始時間取得
'*  引数        : xTenpo　対象店舗CD
'*  　　　　　  : xTanka  対象単価（1～4）
'*  戻り値      : true 成功　false 失敗
'*  備考        :
'*  更新履歴    : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apintidx 
Dim apFlg

    asGetStartTime = False
    apFlg = 0
    For apintidx = 0 To UBound(apstrAllTankaJikan, 2)
        If trim(xTenpo) = trim(apstrAllTankaJikan(2, apintidx)) And trim(xTanka) = trim(apstrAllTankaJikan(1, apintidx)) Then
            apFlg = 1
            Exit For
        End If
    Next
    If apFlg = 1 Then
        apstrTankaJikan(xTanka) = apstrAllTankaJikan(0, apintidx)
    Else
        apstrTankaJikan(xTanka) = ""
        Exit Function
    End If
    
    asGetStartTime = True
End Function

Private Sub asTimeKeisan()
'************************************************************************
'*  関数名　　: Private Sub asTimeKeisan()
'*  版数　　　: 001
'*  機能概要　: 実時間計算
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴  : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim xIdx 
Dim xIdx2 
Dim xFromTime 
Dim xToTime 

Const CON_SYUKKIN = 1       '出勤
Const CON_KYUKEI1 = 2       '休憩1
Const CON_KYUKEI2 = 3       '休憩2
Const CON_KYUKEI3 = 4       '休憩3
Const CON_OUEN = 5          '応援

    'ﾀｲﾑﾃｰﾌﾞﾙｸﾘｱ
    Call cfSetTimeTbl("", "", agintTimeTable, 99,0,"","")
    
    '単価時間設定(ﾀｲﾑﾃｰﾌﾞﾙ)
    For xIdx = TANKA_MAX To 1 Step -1
        If apstrTankaJikan(xIdx) <> "" Then
            If xIdx = TANKA_MAX Then
                xIdx2 = 1
            Else
                xIdx2 = xIdx + 1
            End If
            xFromTime = apstrTankaJikan(xIdx)
            If apstrTankaJikan(xIdx2) = "" Then
                Do Until apstrTankaJikan(xIdx2) <> ""
                    If xIdx2 = TANKA_MAX Then
                        xIdx2 = 1
                    Else
                        xIdx2 = xIdx2 + 1
                    End If
                Loop
                xToTime = apstrTankaJikan(xIdx2)
            Else
                xToTime = apstrTankaJikan(xIdx2)
            End If
            Call cfSetTimeTbl(xFromTime, xToTime, agintTimeTable, xIdx, 0,"","")
        End If
    Next
    
    '出退時間
    Call cfSetTimeTbl(aparyTimeRec(13, 0), aparyTimeRec(20, 0), agintTimeTable, 1, CON_SYUKKIN, aparyTimeRec(3, 0), aparyTimeRec(10, 0))
    
    '休憩時間セット
    For xIdx = 2 To 6 Step 2
        If (aparyTimeRec(xIdx + 12, 0) <> "" And aparyTimeRec(xIdx + 13, 0) = "") Or (aparyTimeRec(xIdx + 12, 0) = "" And aparyTimeRec(xIdx + 13, 0) <> "") Then
            For xIdx2 = 0 To TANKA_MAX
                aparyWorkTime(xIdx2) = 0
            Next
            Exit Sub
        End If
        Call cfSetTimeTbl(aparyTimeRec(xIdx + 12, 0), aparyTimeRec(xIdx + 13, 0), agintTimeTable, 1, xIdx / 2 + 1, aparyTimeRec(xIdx + 2, 0), aparyTimeRec(xIdx + 3, 0))
    Next
    '応援時間
    Call cfSetTimeTbl(aparyTimeRec(21, 0), aparyTimeRec(22, 0), agintTimeTable, 1, CON_OUEN, aparyTimeRec(3, 0), aparyTimeRec(10, 0))
    
    '時間取得
    aparyWorkTime(0) = cfGetJikan(CON_SYUKKIN, agintTimeTable,0,"","")      '勤務時間

    For xIdx = 1 To TANKA_MAX
        aparyWorkTime(xIdx) = cfGetJikan(CON_OUEN, agintTimeTable, xIdx,"","")      '単価?労働時間
    Next
    
    aparyWorkTime(TANKA_MAX + 1) = cfGetJikan(CON_KYUKEI1, agintTimeTable,0,"","")      '休憩1時間
    aparyWorkTime(TANKA_MAX + 2) = cfGetJikan(CON_KYUKEI2, agintTimeTable,0,"","")      '休憩2時間
    aparyWorkTime(TANKA_MAX + 3) = cfGetJikan(CON_KYUKEI3, agintTimeTable,0,"","")      '休憩3時間
    aparyWorkTime(TANKA_MAX + 4) = cfGetJikan(CON_OUEN, agintTimeTable,0,"","")         '応援時間
      
    If cfChkTimeTbl(agintTimeTable) <> "" Then   'データチェック
        aperrFlg="*"
    Else
        aperrFlg=""
    End If
    
End Sub

Public Sub cfSetTimeTbl(xFromTime, xToTime, xTimeTbl(), xMode, xRow, xDakokuFrom, xDakokuTo)
'************************************************************************
'*  関数名　　: Public Sub cfSetTimeTbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: 時間帯A xFromTime～xToTime,xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ,xMode:時間帯ﾓｰﾄﾞ
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴  : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************

Dim xIdx 
Dim xIdx2 
Dim xTimeSpn
Dim xTempTime 

    'ﾀｲﾑﾃｰﾌﾞﾙｸﾘｱ(xMode=99)
    If xMode = 99 Then
        For xIdx = 0 To UBound(xTimeTbl, 1)
            For xIdx2 = 0 To UBound(xTimeTbl, 2)
                xTimeTbl(xIdx, xIdx2) = 0
            Next
        Next
        Exit Sub
    End If
       
    If xDakokuFrom <> "" And xDakokuTo <> "" Then
        If xFromTime >= xToTime And DateDiff("d", xDakokuFrom, xDakokuTo) = 0 Then Exit Sub
    End If
    If Trim(xFromTime) = "" Then Exit Sub
    If xMode >= 0 And (Trim(xFromTime) = "" Or Trim(xToTime) = "") Then Exit Sub
    xTimeSpn = 60 / ((UBound(xTimeTbl, 1) + 1) / 24)
    xTempTime = "00:00"
    For xIdx = 0 To UBound(xTimeTbl, 1)
        '開始時刻・終了時刻大小判定
        If xFromTime < xToTime Then
            If xTempTime >= Format(xFromTime, "hh:nn") And xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        Else
            If xTempTime >= Format(xFromTime, "hh:nn") Or xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        End If
        xTempTime = Format(DateAdd("n", xTimeSpn, xTempTime), "hh:nn")
    Next
    
End Sub

Public Function cfGetJikan(xMode, xaryTimeTbl(), xTankaMode, xFromTime, xToTime)
'************************************************************************
'*  関数名　　: Private Function cfGetJikan()
'*  版数　　　: 001
'*  機能概要　: 時間帯別時間取得
'*  引数　　　: xMode(1:出勤,2:休憩1etc), xaryTable():ﾀｲﾑﾃｰﾌﾞﾙ,
'*  引数　　　: xTankaMode(1:単価1時間etc), xFromTime～xToTime:期間
'*  戻り値　　:
'*  備考　　　: xMode,xTankaModeは自定義
'*  更新履歴　: 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim xTimeSpn
Dim xIdx
Dim xFromIdx
Dim xToIdx
Dim xTempTime 

Const CON_TANKA = 0
Const CON_KINMU = 1
Const CON_REST1 = 2
Const CON_REST2 = 3
Const CON_REST3 = 4
Const CON_OUEN  = 5

    xTimeSpn = 60 / ((UBound(xaryTimeTbl, 1) + 1) / 24)
    xTempTime = 0
    If xFromTime = "" Then
        xFromIdx = 0
    End If
    If xFromTime = "" Then
        xToIdx = UBound(xaryTimeTbl, 1)
    End If
      
    For xIdx = xFromIdx To xToIdx
        If xMode = CON_OUEN Then
            If xaryTimeTbl(xIdx, CON_REST1) = 0 And xaryTimeTbl(xIdx, CON_REST2) = 0 And xaryTimeTbl(xIdx, CON_REST3) = 0 _
               And (xTankaMode = xaryTimeTbl(xIdx, CON_TANKA) Or xTankaMode = 0) Then
                xTempTime = xTempTime + xaryTimeTbl(xIdx, xMode)
            End If
        Else
            xTempTime = xTempTime + xaryTimeTbl(xIdx, xMode)
        End If
    Next
    cfGetJikan = xTempTime * xTimeSpn / 60
    
End Function


Private Function cfChkTimeTbl(xAryTemp())
'************************************************************************
'*  関数名　　: cfChkTimeTbl()
'*  版数　　　: 001
'*  機能概要　: データチェック
'*  引数　　　: xAryTemp
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xChkFlg

    cfChkTimeTbl = ""   '戻値初期化
    
    For xIdx = 0 To UBound(xAryTemp, 1)
        '休憩時間チェック
        xChkFlg = 0 'ﾌﾗｸﾞ初期化
        For xIdx2 = 2 To 4
            xChkFlg = xChkFlg + xAryTemp(xIdx, xIdx2)
        Next
        If xChkFlg > 1 Then '休憩時間重複ﾁｪｯｸ
            cfChkTimeTbl = "休憩時間が重複しています"
            Exit Function
        ElseIf xChkFlg = 1 And xAryTemp(xIdx, 1) = 0 Then
            cfChkTimeTbl = "休憩時間の設定が誤っています"
            Exit Function
        End If
        If xAryTemp(xIdx, 1) = 0 And xAryTemp(xIdx, 5) <> 0 Then
            cfChkTimeTbl = "*"
            Exit Function
        End If
    Next
    
End Function
%>

<%
Function afReportHTMLDay()
'************************************************************************
'*  関数名　　: Function afReportHTMLDay() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTMLDay = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク抽出ＳＱＬ
	xSql = "select * , right('0000000'+convert(varchar,企業CD),8)+right('000'+convert(varchar,店舗CD1),4) AS 改ページキー"
	xSql = xSql & " ,SUBSTRING(年月日,1,4)+'年'+ SUBSTRING(年月日,6,2)+'月'+SUBSTRING(年月日,9,2)+'日('+ 曜日+')' as 対象日 "
	xSql = xSql & "FROM SVB_勤怠一覧表 "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " "
	xSql = xSql & "ORDER BY case when 企業CD=" & SESSION("Wk_ComCd") & " then 0 else 企業CD end,店舗CD1"
	xSql = xSql & ",応援ﾌﾗｸﾞ,社員区分,case when 応援ﾌﾗｸﾞ=0 then 社員CD else 0 end, case when 応援ﾌﾗｸﾞ=0 then '' else ｶﾅ氏名 end "

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(2)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(1)
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbro020_1.xml"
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
		call cfSrchWriteEndLog(false,agstrSystemDate)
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
	
	afReportHTMLDay = True

End Function
%>
<%

function afWorkInsertSyain()
'************************************************************************
'*  関数名      : afWorkInsertSyain
'*  版数        : 001
'*  機能概要    : データ抽出(従業員別)
'*  引数        : 無し
'*  戻り値      : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考        :
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする  by nishimura
'*              : 2006/06/05 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応、ﾚｽﾎﾟﾝｽUP（空行の挿入方法変更） by大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xSqlYMD
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	

	Dim agProgcnt
	Dim agProgval	
	
	On Error Resume Next
		
	afWorkInsertSyain = SQL_NG
	
	agstrNengetu = Request("selYear") & "/" & Request("selMonth")	
	
	'----------------------------------------------
	'①帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gbr180")
		call asErrorHTML(2)
		exit Function		
	End If	
	
	'--------------------------------------------------------------------
	'②B_勤怠Fから対象月度データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO [dbo].[SVB_勤怠一覧表]"
	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R], [社員CD], [氏名], "
	xSql = xSql & "[月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], "
	xSql = xSql & "[社員区分], [社員区分名], [出勤区分], [出勤区分名], [出勤時間], [退勤時間], "
	xSql = xSql & "[休憩1開始時間], [休憩1終了時間], [休憩2開始時間], [休憩2終了時間], [休憩3開始時間], [休憩3終了時間], [実労働時間], "
	xSql = xSql & "[単価1時間], [単価2時間], [単価3時間], [単価4時間], [休憩時間], [人件費], [ｴﾗｰ]) "
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
	xSql = xSql & ", B_勤怠F.企業CD "
	xSql = xSql & ", " & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & ", " & xstrItemKigyoNM_L & " AS 企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ", case when B_勤怠F.企業CD=" & session("Wk_ComCd") & " then '' else "	 & xstrItemKigyoNM_R & " end AS 企業名称R"	
	else
		xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
	end if		
	xSql = xSql & ", B_勤怠F.社員CD, M_社員.氏名"
	xSql = xSql & ",'" & agstrNengetu & "' AS 月度"
	xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN "
	xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
	xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END AS 期間"
	xSql = xSql & ", B_勤怠F.年月日"
	xSql = xSql & ", DATEPART(WEEKDAY,B_勤怠F.年月日) AS 曜日区分"
	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,B_勤怠F.年月日),1) AS 曜日"
	xSql = xSql & ", 0 AS 応援フラグ"
	xSql = xSql & ", M_店舗.店舗CD," & xstrItemTenpoNM   & " AS 店舗名称"	
	xSql = xSql & ", 0,''"
	xSql = xSql & ", M_社員.社員区分"
	xSql = xSql & ", CASE WHEN M_社員.社員区分 = 0 THEN '社' ELSE"
	xSql = xSql & "  CASE WHEN M_社員.社員区分 = 1 THEN 'Ｐ' ELSE 'Ａ' END END AS 社員区分名"
	xSql = xSql & ", B_勤怠F.勤務区分"
	xSql = xSql & ", (CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & "  (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & "  (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & "  (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & "  (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & "  (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE '忌引'"
	xSql = xSql & "  END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ", B_勤怠F.出勤時間, B_勤怠F.退勤時間"
	xSql = xSql & ", B_勤怠F.休憩1開始時間, B_勤怠F.休憩1終了時間"
	xSql = xSql & ", B_勤怠F.休憩2開始時間, B_勤怠F.休憩2終了時間"
	xSql = xSql & ", B_勤怠F.休憩3開始時間, B_勤怠F.休憩3終了時間"
	xSql = xSql & ", B_勤怠F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ", B_勤怠F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 	
	xSql = xSql & ", B_勤怠F.休憩1時間 + B_勤怠F.休憩2時間 + B_勤怠F.休憩3時間 AS 休憩時間"

	'人件費
	xSql = xSql & ",CASE WHEN 勤怠締集計.単価1 is null THEN "
	xSql = xSql & "	 CASE WHEN (B_勤怠F.年月日<M_社員.新単価開始日 OR M_社員.新単価開始日 Is Null OR M_社員.新単価開始日='' OR M_社員.新単価開始日='9999/99/99') THEN "			
	xSql = xSql & "	" & apstrHasu & "("		
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(M_社員.単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next			
	xSql = left(xSql,len(xSql)-1) & "	" & apint & ") ELSE "
	xSql = xSql & "	" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(M_社員.新単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next		
	xSql = left(xSql,len(xSql)-1) & " " & apint & ") END "
	xSql = xSql & " ELSE"
	xSql = xSql & "	 CASE WHEN (B_勤怠F.年月日<勤怠締集計.新単価開始日 OR 勤怠締集計.新単価開始日 Is Null OR 勤怠締集計.新単価開始日='' OR 勤怠締集計.新単価開始日='9999/99/99') THEN "
	xSql = xSql & "	" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "	(勤怠締集計.単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next		
	xSql = left(xSql,len(xSql)-1) & "	" & apint & ") ELSE "
	xSql = xSql & "			" & apstrHasu & "("
	for xIdx = 1 to TANKA_MAX
		xSql = xSql & "(勤怠締集計.新単価" & xIdx & " * B_勤怠F.単価" & xIdx & "時間) +"
	next	
	xSql = left(xSql,len(xSql)-1) & " " & apint & ")END END "
	xSql = xSql & " as 人件費 "
	'ｴﾗｰ
	xSql = xSql & ",case when B_勤怠F.勤務区分<=1 "  '通常 or 休出
	xSql = xSql & "  then case when B_勤怠F.実労働時間 =0 then '*' else '' end"
	xSql = xSql & "  else case when B_勤怠F.実労働時間<>0 then '*' else '' end"
	xSql = xSql & " end as ｴﾗｰ "
	
	xSql = xSql & " "
	xSql = xSql & "FROM B_勤怠F"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_勤怠基本"
	xSql = xSql & " ON B_勤怠F.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_社員"
	xSql = xSql & " ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_企業"
	xSql = xSql & " ON B_勤怠F.企業CD = M_企業.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_店舗"
	xSql = xSql & " ON B_勤怠F.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND B_勤怠F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠締集計F AS 勤怠締集計"
	xSql = xSql & " ON  B_勤怠F.企業CD = 勤怠締集計.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = 勤怠締集計.社員CD"
	xSql = xSql & " AND 勤怠締集計.年月 = '" & agstrNengetu & "'"
	xSql = xSql & " "
	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	xSql = xSql  & "WHERE B_勤怠F.企業CD = " & aglngKigyoCd
	xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0 THEN "
	xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
	xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END = '" & agstrNengetu & "'"
	xSql = xSql  & " AND B_勤怠F.年月日 <='" & format(now,"yyyy/mm/dd") & "'"
	xSql = xSql  & " AND B_勤怠F.勤務区分<>2"
		
	if agstrSyainCd <> "" then
		xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xSql = xSql  & " AND M_店舗.店舗CD = " & aglngTenpoCd
	end if
	if agintJugyoinKbn = 0 then
		xSql = xSql  & " AND M_社員.社員区分 = 0"
	elseif agintJugyoinKbn = 1 then
		xSql = xSql  & " AND M_社員.社員区分 <> 0"
	end if
	
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkInsertSyain(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(2)
		exit Function
	end if	
	'検索データ無し
	if xCnt = 0 then
		call asErrorHTML(1)
		afWorkInsertSyain = SQL_DATA_NONE
		exit Function
	end if

	'社員CD指定時→画面に氏名を表示
	if agstrSyainCd <> "" then
	
		xSQL = "SELECT 氏名 FROM M_社員 WHERE 企業CD = " & aglngKigyoCD  & " AND 社員CD = " & agstrSyainCd
		call cfGetSearchData(xSQL,SyainNM,false)	
	%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "<%=SyainNM%>";
		//-->
		</script>
	<%
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
	agProgcnt = 0
	agProgval = 0
'☆☆☆　Satus表示　☆☆☆☆
	
	'--------------------------------------------------------------------
	'②月度の空行作成
	'--------------------------------------------------------------------
	
	'ワーク抽出	
	xStr = "SELECT 企業CD,企業名称L,isnull(convert(varchar,企業CDL),'null') 企業CDL,企業名称R,社員CD,氏名,期間,店舗CD1,店舗名称1"
	xStr = xStr & ",社員区分,社員区分名, 部署CD,部署名称,管理区分CD,管理区分名称,年月日 "
	xStr = xStr & ""
	xStr = xStr & " FROM SVB_勤怠一覧表 "
	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & agstrSystemDate & "'"
	xStr = xStr & " ORDER BY 企業CD,店舗CD1,社員CD, 年月日"
	
    objRs.Open xStr, objConn
    
    '変数に格納
	xWork_KaisyaCD = objRs("企業CD")
	xWork_KaisyaCDL = objRs("企業CDL")
    xWork_KaisyaNmL = objRs("企業名称L")
    xWork_KaisyaNmR = objRs("企業名称R")
    xWork_SyainCd = objRs("社員CD")
    xWork_SyainNm = objRs("氏名")
    xWork_Date_Fr = cDate(left(objRs("期間"),10))
    xWork_Date_To = cDate(mid(objRs("期間"),11,10))
    xWork_TenpCd = objRs("店舗CD1")
    xWork_TenpNm = objRs("店舗名称1")
    xWork_SyainKbn = objRs("社員区分")
    xWork_SyainKbnNm = objRs("社員区分名")
    xWork_Date = xWork_Date_Fr
 
    do until objRs.EOF
        
        '企業or店舗or社員ブレイク
        if cstr(xWork_KaisyaCD) <> cstr(objRs("企業CD")) or _
				cstr(xWork_TenpCd) <> cstr(objRs("店舗CD1")) or _
				cstr(xWork_SyainCd) <> cstr(objRs("社員CD")) then
        
			do until format(xWork_Date,"yyyymmdd") > format(xWork_Date_To,"yyyymmdd")
						
				if xSqlYMD = "" then 
					xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
				else					
					xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
				end if 	
						
				'1日加算
				xWork_Date = DateAdd("d",1,xWork_Date)
								
			loop
					
			'空行一括作成
			if afInsWork_Karagyo_ALL(xSqlYMD) = false then
				exit function
			end if				
			
			'変数に格納
			xWork_KaisyaCD = objRs("企業CD")
			xWork_KaisyaCDL = objRs("企業CDL")
			xWork_KaisyaNmL = objRs("企業名称L")
			xWork_KaisyaNmR = objRs("企業名称R")
			xWork_SyainCd = objRs("社員CD")
			xWork_SyainNm = objRs("氏名")
			xWork_Date_Fr = cDate(left(objRs("期間"),10))
			xWork_Date_To = cDate(mid(objRs("期間"),11,10))
			xWork_TenpCd = objRs("店舗CD1")
			xWork_TenpNm = objRs("店舗名称1")
			xWork_SyainKbn = objRs("社員区分")
			xWork_SyainKbnNm = objRs("社員区分名")
			xWork_Date = xWork_Date_Fr
			xSqlYMD=""
			
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(objRs("年月日"),"yyyymmdd")
			
			if xSqlYMD = "" then 
				xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
			else					
				xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
			end if 	
		
			'1日加算
			xWork_Date = DateAdd("d",1,xWork_Date)

		loop
			
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
        
        objRs.MoveNext
    
'☆☆☆　Satus表示　☆☆☆☆
		agProgcnt = agProgcnt + 10 / xcnt
		if agProgval <> cint(agProgcnt) then
			call csSetPGSTATUS_Bar(cint(agProgcnt) - agProgval)
			agProgval = cint(agProgcnt)
		end if
'☆☆☆　Satus表示　☆☆☆☆
        
    loop
   
    '終了処理
	do until format(xWork_Date,"yyyymmdd") > format(xWork_Date_To,"yyyymmdd")
				
		if xSqlYMD = "" then 
			xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
		else					
			xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
		end if 	
		
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
								
	loop

	'空行一括作成
	if afInsWork_Karagyo_ALL(xSqlYMD) = false then
		exit function
	end if	

	objRs.Close          
	
	afWorkInsertSyain = SQL_SUCCESS
	
end function
%>

<%
function afInsWork_Karagyo_ALL(vSqlYMD)
'************************************************************************
'*  関数名      : afInsWork_Karagyo_ALL
'*  版数        : 001
'*  機能概要    : ワーク作成（空行）　
'*  引数        : vSqlYMD ：空行登録対象の日付抽出用SQL
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴　	: 2010/03/01 Rev 10.3.1 ﾚｽﾎﾟﾝｽ対応（空行を従業員ごとに一括登録） by大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	
	on error resume next
	afInsWork_Karagyo_ALL = false
	
	if vSqlYMD = "" then
		afInsWork_Karagyo_ALL = True
		exit function
	end if
	
	'--------------------------------------------------------------------
	'ワークに空行(公休)を挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO [dbo].[SVB_勤怠一覧表]"
	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R],"
	xSql = xSql & "  [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ],"
	xSql = xSql & "  [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], "
	xSql = xSql & "  [出勤区分], [出勤区分名] ) "
	xSql = xSql &  " select "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
	xSql = xSql & ", " & xWork_KaisyaCD & ", " & xWork_KaisyaCDL & ""
	xSql = xSql & ",'" & xWork_KaisyaNmL & "', '" & xWork_KaisyaNmR & "'"
	xSql = xSql & ", " & xWork_SyainCd & ", '" & xWork_SyainNm & "'"
	xSql = xSql & ",'" & agstrNengetu & "'"
	xSql = xSql & ",'" & xWork_Date_Fr & xWork_Date_To & "'"
	xSql = xSql & ",WK空行年月日.年月日"
	xSql = xSql & ", DATEPART(WEEKDAY,WK空行年月日.年月日)"
	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1)"
	xSql = xSql & ", 0"
	xSql = xSql & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
	xSql = xSql & ", 0,''"
	xSql = xSql & "," & xWork_SyainKbn & ",'" & xWork_SyainKbnNm & "'"
	xSql = xSql & ", 2,'公休' "	
	xSql = xSql & " from (" & vSqlYMD & " ) as WK空行年月日"
	xSql = xSql & " where 年月日 <='" & format(now,"yyyy/mm/dd") & "'"
   
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_Karagyo_ALL(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(2)
		exit Function
	end if	

	afInsWork_Karagyo_ALL = true
	
end function
%>


<%
Function afReportHTMLSyain()
'************************************************************************
'*  関数名　　: Function afReportHTMLSyain() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx
	Dim xSqlOrderElem

On Error Resume Next
	
	afReportHTMLSyain = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク抽出ＳＱＬ
	xSql = "SELECT SVB_勤怠一覧表.* "
	xSql = xSql & ", right('0000000'+convert(varchar,企業CD),8)+right('0000'+convert(varchar,店舗CD1),8)+right('00000000'+convert(varchar,社員CD),8) AS 改ページキー"
	xSql = xSql & ",left(月度,4)+'年'+ SUBSTRING(月度,6,2)+'月度　　' "
	xSql = xSql & " +'['+left(期間,4)+'年'+SUBSTRING(期間,6,2)+'月'+SUBSTRING(期間,9,2)+'日～'+"
	xSql = xSql & " case when SUBSTRING(期間,11,10)>='" & format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "   then '" & format(now,"yyyy年mm月dd日") & "]'"
	xSql = xSql & "   else SUBSTRING(期間,11,4)+'年'+SUBSTRING(期間,16,2)+'月'+SUBSTRING(期間,19,2)+'日]' end as 年月度"
	xSql = xSql & " FROM SVB_勤怠一覧表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " ORDER BY case when 企業CD=" & SESSION("Wk_ComCd") & " then 0 else 企業CD end,店舗CD1,社員区分,社員CD,年月日"

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(2)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(1)
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbro020_2.xml"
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
		call cfSrchWriteEndLog(false,agstrSystemDate)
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
	
	afReportHTMLSyain = True

End Function
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ※SVF化のため廃止　
'*  更新履歴　: 2001/02/16 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'************************************************************************
	
	'******変数宣言******
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim apstrShimebiPA
	Dim apintFlgPA
	Dim apintIdx
	
	Dim apSyainKbn
	'******引継データセット******
	'SESSIONID
	agstrSessionID = Session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")

	'引継年月
	'if (Request("selMonth") < 10) then
		agstrNengetu = Request("selYear") & "/" & Request("selMonth")
	'else
	'	agstrNengetu = Request("selYear") & "/" & Request("selMonth")
	'end if	
	
	'引継店舗CD
	if request("selTenpo") = "NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	'社員CD
	'if request("txtSyainCd") = null then
	if (request("txtSyainCd") = null or request("txtSyainCd") = "") then
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	
	if agintTenpoKbn = 0 and agintKintaiSyuseiKbn = 1 and agstrSyainCd <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD = " & aglngKigyoCD  & " AND 社員CD = " & agstrSyainCd
		call cfGetSearchData(xSQL,apSyainKbn,true)
		if apSyainKbn <> "" then
			if cint(apSyainKbn) = 0 then
				call asErrorHTML(4)
				exit sub
			end if
		end if
	end if
	
	
	'******データの存在チェック******
	'データベース接続
	call cfConnectDatabase
	
	if agstrSyainCd <> "" then
		'xstr = "select 氏名 from M_社員 " & _
		'	   " where 企業CD=" & aglngKigyoCd & _
		'	   " AND 社員CD = " & agstrSyainCd
		'objRS.Open xStr,objConn
		'if objRS.eof or objRS.bof then
		'	objRs.close			  '該当データ無し
		'	call cfCloseDatabase  '接続解除
		'	call asErrorHTML(1)%>
		<!--	<script Language="JavaScript">
			<!--
				parent.list.idSyainNm.innerText = "";
			//-->
			</script><%
	'		exit sub
	'	end if
	'	SyainNM = ""
	'	SyainNM = objrs("氏名")
	'	objRs.close
	'end if%>
	<!--<script Language="JavaScript">
	<!--
		parent.list.idSyainNm.innerText = "<%=SyainNM%>";
	//-->
	</script>
	<% 
	end if
	'★★★★★★★★★締日の存在チェック
	xstr = "select 締日,締日PA,日付切替時刻,月度ﾌﾗｸﾞ,金額計算端数,月度ﾌﾗｸﾞPA from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	aglngGetuFlg = objrs("月度ﾌﾗｸﾞ")
	agstrShimebi = objrs("締日")
	aglngHasu = objrs("金額計算端数")
	apstrShimebiPA = objrs("締日PA")
	apintFlgPA = objrs("月度ﾌﾗｸﾞPA")
	objRs.close
	
	call csGetGetudoDate(agstrNengetu,agstrShimebi,aglngGetuFlg,agstrNengetuFrom,agstrNengetuTo)
	call csGetGetudoDate(agstrNengetu,apstrShimebiPA,apintFlgPA,agstrNengetuFromPA,agstrNengetuToPA)
	'勤怠基本存在チェック
	xstr = "select * from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	objRs.close
	
	if agstrNengetuTo >= format(now,"yyyy/mm/dd") then
		agstrNengetuTo = format(now,"yyyy/mm/dd")
	end if
	if agstrNengetuToPA >= format(now,"yyyy/mm/dd") then
		agstrNengetuToPA = format(now,"yyyy/mm/dd")
	end if

	xstr=""
	'--------------------------------
	'	所属店舗ごとに帳票を作成する
	'--------------------------------
'検索条件絞込み対応 2001/12/11 by yamamura --s
	if cint(agintJugyoinKbn)<>1 then
		xstr = "select B_勤怠F.*,VM_従業員.氏名,VM_従業員.社員区分, " 
		for apintIdx = 1 to TANKA_MAX
			xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.新単価" & apintIdx & " else 勤怠締集計.新単価" & apintIdx & " end as 新単価" & apintIdx & "," 
			xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.単価" & apintIdx & " else 勤怠締集計.単価" & apintIdx & " end as 単価" & apintIdx & "," 
		next
		xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.新単価開始日 else 勤怠締集計.新単価開始日 end as 新単価開始日," 
		xstr = xstr & "M_店舗.店舗名称, " 
		xstr = xstr & "M_企業.企業名称 " 
		xstr = xstr & "FROM " 
		xstr = xstr & "B_勤怠F LEFT JOIN M_店舗 ON "  
		xstr = xstr & "B_勤怠F.企業CD = M_店舗.企業CD AND B_勤怠F.店舗CD = M_店舗.店舗CD " 
		xstr = xstr & "LEFT JOIN VM_従業員 ON " 
		xstr = xstr & "B_勤怠F.企業CD = VM_従業員.企業CD AND B_勤怠F.社員CD = VM_従業員.社員CD " 
		xstr = xstr & "LEFT JOIN M_企業 ON " 
		xstr = xstr & "B_勤怠F.企業CD = M_企業.企業CD " 
		xstr = xstr & "LEFT JOIN (SELECT * FROM B_勤怠締集計F " 
		xstr = xstr & "WHERE 年月 = '" & agstrNengetu & "') AS 勤怠締集計 ON " 
		xstr = xstr & "B_勤怠F.企業CD = 勤怠締集計.企業CD AND B_勤怠F.社員CD = 勤怠締集計.社員CD " 
		xstr = xstr & "WHERE " 
		xstr = xstr & "B_勤怠F.企業CD = " & Session("wk_ComCD") & " " 
		xstr = xstr & "and B_勤怠F.年月日 >= '" & agstrNengetuFrom & "' " 
		xstr = xstr & "and B_勤怠F.年月日 <= '" & agstrNengetuTo & "' " 
		xstr = xstr & "and B_勤怠F.勤務区分<>2 " 
		xstr = xstr & "and VM_従業員.社員区分 = 0 "
		if agstrSyainCd <> "" then
			xstr = xstr & "and B_勤怠F.社員CD = " & agstrSyainCd & " "
		end if
		if aglngTenpoCd <> "" then
			xstr = xstr  & "and B_勤怠F.店舗CD = " & aglngTenpoCd & " " _
						 & "and M_店舗.店舗CD = " & aglngTenpoCd & " " 
		end if
    end if
   	
	if cint(agintJugyoinKbn)=2 then
		xstr = xstr & " UNION " 
	end if
	
	if cint(agintJugyoinKbn)<>0 then
		xstr = xstr & "select B_勤怠F.*,VM_従業員.氏名,VM_従業員.社員区分, " 
		for apintIdx = 1 to TANKA_MAX
			xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.新単価" & apintIdx & " else 勤怠締集計.新単価" & apintIdx & " end as 新単価" & apintIdx & "," 
			xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.単価" & apintIdx & " else 勤怠締集計.単価" & apintIdx & " end as 単価" & apintIdx & "," 
		next		
		xstr = xstr & "CASE WHEN 勤怠締集計.新単価1 is null then VM_従業員.新単価開始日 else 勤怠締集計.新単価開始日 end as 新単価開始日," 
		xstr = xstr & "M_店舗.店舗名称, " 
		xstr = xstr & "M_企業.企業名称 "
		xstr = xstr & "FROM " 
		xstr = xstr & "B_勤怠F LEFT JOIN M_店舗 ON " 
		xstr = xstr & "B_勤怠F.企業CD = M_店舗.企業CD AND B_勤怠F.店舗CD = M_店舗.店舗CD " 
		xstr = xstr & "LEFT JOIN VM_従業員 ON " 
		xstr = xstr & "B_勤怠F.企業CD = VM_従業員.企業CD AND B_勤怠F.社員CD = VM_従業員.社員CD " 
		xstr = xstr & "LEFT JOIN M_企業 ON " 
		xstr = xstr & "B_勤怠F.企業CD = M_企業.企業CD " 
		xstr = xstr & "LEFT JOIN (SELECT * FROM B_勤怠締集計F " 
		xstr = xstr & "WHERE 年月 = '" & agstrNengetu & "' ) AS 勤怠締集計 ON " 
		xstr = xstr & "B_勤怠F.企業CD = 勤怠締集計.企業CD AND B_勤怠F.社員CD = 勤怠締集計.社員CD " 
		xstr = xstr & "WHERE " 
		xstr = xstr & "B_勤怠F.企業CD = " & Session("wk_ComCD") & " " 
		xstr = xstr & "and B_勤怠F.年月日 >= '" & agstrNengetuFromPA & "' " 
		xstr = xstr & "and B_勤怠F.年月日 <= '" & agstrNengetuToPA & "' " 
		xstr = xstr & "and B_勤怠F.勤務区分<>2 " 
		xstr = xstr & "and VM_従業員.社員区分 <> 0 "
		if agstrSyainCd <> "" then
			xstr = xstr & "and B_勤怠F.社員CD = " & agstrSyainCd & " "
		end if
		if aglngTenpoCd <> "" then
			xstr = xstr  & "and B_勤怠F.店舗CD = " & aglngTenpoCd & " " _
						 & "and M_店舗.店舗CD = " & aglngTenpoCd & " " 
		end if
	end if
'検索条件絞込み対応 2001/12/11 by yamamura --e

    xstr = xstr & "order by B_勤怠F.店舗CD asc,VM_従業員.社員区分 asc,B_勤怠F.社員CD asc,B_勤怠F.年月日 asc"
    
    objRS.Open xStr,objConn
    if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(1)
		exit sub
	end if
	if agstrSyainCd <> "" then%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "";
		//-->
		</script><%
		SyainNM = ""
		SyainNM = objrs("氏名")
		%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "<%=SyainNM%>";
		//-->
		</script>
	<%end if
	objRs.close
'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GBR020 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
	iWhichRpt = CInt(Request.QueryString("cboReport"))


	rptServer.Report = cint(RPT_GBR020)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	rptServer.SQL = ""

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・支払日)
	rptServer.PagePtn = Request.QueryString("hidPage")
	rptServer.DatePtn = Request.QueryString("hidDate")
	rptServer.timePtn = Request.QueryString("hidTime")
	
	rptServer.gbr020_KigyoCd = Session("wk_ComCD")
	if aglngTenpoCd <> "" then
		rptServer.gbr020_TenpoCd = aglngTenpoCd
	end if
'	if agstrSyainCd <> "" then
'		rptServer.gbr020_SyainCd = agstrSyainCd
'	end if
	if agstrSyainCd <> "" then
		rptServer.gbr020_SyainCd = agstrSyainCd
	else
		rptServer.gbr020_SyainCd = 0
	end if
	
	'★★★★★★★★★開始日と締日を格納
	rptServer.gbr020_Nengetuto = agstrNengetuTo
	rptServer.gbr020_Nengetufrom = agstrNengetuFrom
	rptServer.gbr020_NengetutoPA = agstrNengetuToPA
	rptServer.gbr020_NengetufromPA = agstrNengetuFromPA
	rptServer.gbr020_Nengetu = agstrNengetu
	
	'***** INS -S-
	rptServer.gbr020_Hasu    = aglngHasu
	'***** INS -E-

	rptServer.SQL = xstr
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	
<%
Sub asOpenRptDay()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ※SVF化のため廃止　
'*  更新履歴　: 2001/02/16 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'************************************************************************
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim apstrShimebiPA
	Dim Getudo
	Dim GetudoPA
	Dim apintFlgPA
	Dim apstrTemp()
	Dim aplngCnt
	Dim apstrTankaKaishi
	Dim apintidx
	Dim apSyainKbn
	'******引継データセット******
	'SESSIONID
	agstrSessionID = Session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")

	'引継年月
	'if (Request("selMonth") < 10) then
		agstrNengetu = Request("selYear") & "/" & Request("selMonth") & "/" & request("selDay")
	'else
	'	agstrNengetu = Request("selYear") & "/" & Request("selMonth")
	'end if	
	
	'引継店舗CD
	if request("selTenpo") = "NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	'社員CD
	'if request("txtSyainCd") = null then
	if (request("txtSyainCd") = null or request("txtSyainCd") = "") then
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	
	if agintTenpoKbn = 0 and agintKintaiSyuseiKbn = 1 and agstrSyainCd <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD = " & aglngKigyoCD  & " AND 社員CD = " & agstrSyainCd
		call cfGetSearchData(xSQL,apSyainKbn,true)
		if apSyainKbn <> "" then
			if cint(apSyainKbn) = 0 then
				call asErrorHTML(4)
				exit sub
			end if
		end if
	end if
	
	'******データの存在チェック******
	'データベース接続
	call cfConnectDatabase
	
	if agstrSyainCd <> "" then
		'xstr = "select 氏名 from M_社員 " & _
		'	   " where 企業CD=" & aglngKigyoCd & _
		'	   " AND 社員CD = " & agstrSyainCd
		'objRS.Open xStr,objConn
		'if objRS.eof or objRS.bof then
	   ' 	objRs.close			  '該当データ無し
		'	call cfCloseDatabase  '接続解除
		'	call asErrorHTML(1)%>
		<!--	<script Language="JavaScript">
			<!--
				parent.list.idSyainNm.innerText = "";
			//-->
			</script><%
	'		exit sub
	'	end if
	'	SyainNM = ""
	'	SyainNM = objrs("氏名")
	'	objRs.close
	'end if%>
	<!-- <script Language="JavaScript">
	<!--
		parent.list.idSyainNm.innerText = "<%=SyainNM%>";
	//-->
	</script>
	<% 
	end if
	'締日の存在チェック
	xstr = "select 締日,締日PA,日付切替時刻,月度ﾌﾗｸﾞ,金額計算端数,月度ﾌﾗｸﾞPA from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	aglngGetuFlg = objrs("月度ﾌﾗｸﾞ")
	agstrShimebi = objrs("締日")
	aglngHasu = objrs("金額計算端数")
	apstrShimebiPA = objrs("締日PA")
	apintFlgPA = objrs("月度ﾌﾗｸﾞPA")
	objRs.close
	call csGetGetudo(agstrNengetu,agstrShimebi,aglngGetuFlg,Getudo)
	call csGetGetudo(agstrNengetu,apstrShimebiPA,apintFlgPA,GetudoPA)
	'call csGetGetudoDate(agstrNengetu,agstrShimebi,aglngGetuFlg,agstrNengetuFrom,agstrNengetuTo)
	
	'勤怠基本存在チェック
	xstr = "select * from M_勤怠基本 where 企業CD =" & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(25)
		exit sub
	end if
	objRs.close
	
	    '-------------------単価追加対応---------------------------------
    xStr = "execute PB_時間帯 " & aglngKigyoCd & ",'" & agstrNengetu & "',0,',M_企業勤務ﾊﾟﾀｰﾝ.開始時間'"
    select case cfMkArraySearchData(xStr,aplngCnt,apstrTemp,false)
	Case SQL_DATA_NONE

	Case SQL_NG
		call asErrorHTML(2)
	    exit sub
	case SQL_SUCCESS
		apstrTankaKaishi = ""
		for apintidx = 0 to ubound(apstrTemp,2)
			apstrTankaKaishi = apstrTankaKaishi & right("0000" & cstr(apstrTemp(2,apintidx)),4)
			apstrTankaKaishi = apstrTankaKaishi & right("00" & cstr(apstrTemp(1,apintidx)),2)
			apstrTankaKaishi = apstrTankaKaishi & right("0000" & cstr(apstrTemp(0,apintidx)),5)
		next
	end select
    '-------------------*****END*****--------------------------------

	'---------------------------------
	'	所属店舗ごとに帳票を作成する
	'---------------------------------

	xstr = "SELECT B_勤怠F.企業CD, B_勤怠F.社員CD, B_勤怠F.年月日, B_勤怠F.店舗CD, " _
		 & "M_店舗.店舗名称, M_企業.企業名称, M_社員.氏名 , M_社員.社員区分 " _
		 & "FROM ((M_企業 INNER JOIN B_勤怠F ON M_企業.企業CD = B_勤怠F.企業CD) " _
		 & "INNER JOIN M_店舗 ON (B_勤怠F.企業CD = M_店舗.企業CD) " _
		 & "AND (B_勤怠F.店舗CD = M_店舗.店舗CD)) " _
		 & "INNER JOIN M_社員 ON B_勤怠F.社員CD = M_社員.社員CD AND B_勤怠F.企業CD = M_社員.企業CD " _
		 & "WHERE (B_勤怠F.企業CD=" & aglngKigyoCd & ") AND (B_勤怠F.年月日='" & agstrNengetu & "') " _
		 & "AND (B_勤怠F.勤務区分<>2) "
'検索条件絞込み対応 2001/12/11 by yamamura --s
	select case cint(agintJugyoinKbn)
	case 0
		xstr = xstr & "and M_社員.社員区分 = 0 " 
	case 1
		xstr = xstr & "and M_社員.社員区分 <> 0 " 
	case else
	end select
'検索条件絞込み対応 2001/12/11 by yamamura --e
	
	if agstrSyainCd <> "" then
		xstr = xstr & "and B_勤怠F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xstr = xstr  & "and B_勤怠F.店舗CD = " & aglngTenpoCd & " "
	end if

	xstr = xstr & " UNION "
	
	xstr = xstr & "SELECT B_応援F.企業CD, B_応援F.社員CD, B_応援F.年月日, B_応援F.店舗CD, " _
		 & "M_店舗.店舗名称, M_企業.企業名称, M_社員.氏名 , M_社員.社員区分 " _
		 & "FROM ((M_企業 INNER JOIN B_応援F ON M_企業.企業CD = B_応援F.企業CD) " _
		 & "INNER JOIN M_店舗 ON (B_応援F.企業CD = M_店舗.企業CD) " _
		 & "AND (B_応援F.店舗CD = M_店舗.店舗CD)) " _
		 & "INNER JOIN M_社員 ON B_応援F.社員CD = M_社員.社員CD AND B_応援F.企業CD = M_社員.企業CD " _
		 & "WHERE (((B_応援F.企業CD)=" & aglngKigyoCd & ") AND ((B_応援F.年月日)='" & agstrNengetu & "')) "        
'検索条件絞込み対応 2001/12/11 by yamamura --s
	select case cint(agintJugyoinKbn)
	case 0
		xstr = xstr & "and M_社員.社員区分 = 0 " 
	case 1
		xstr = xstr & "and M_社員.社員区分 <> 0 " 
	case else
	end select
'検索条件絞込み対応 2001/12/11 by yamamura --e
	if agstrSyainCd <> "" then
		xstr = xstr & "and B_応援F.社員CD = " & agstrSyainCd & " "
	end if
	if aglngTenpoCd <> "" then
		xstr = xstr  & "and B_応援F.店舗CD = " & aglngTenpoCd & " "
	end if
	
    xstr = xstr & "order by B_勤怠F.店舗CD,M_社員.社員区分, B_勤怠F.社員CD"

    objRS.Open xStr,objConn
    if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(1)
		exit sub
	end if
	
	if agstrSyainCd <> "" then%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "";
		//-->
		</script><%
		SyainNM = ""
		SyainNM = objrs("氏名")
		%>
		<script Language="JavaScript">
		<!--
			parent.list.idSyainNm.innerText = "<%=SyainNM%>";
		//-->
		</script>
	<%end if
	objRs.close
	
'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GBR030 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
	iWhichRpt = CInt(Request.QueryString("cboReport"))


	rptServer.Report = cint(RPT_GBR030)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	rptServer.SQL = ""

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・支払日)
	rptServer.PagePtn = Request.QueryString("hidPage")
	rptServer.DatePtn = Request.QueryString("hidDate")
	rptServer.timePtn = Request.QueryString("hidTime")
'検索条件絞込み対応 2001/12/11 by yamamura --s
	rptServer.gbr030_JugyoinKbn = agintJugyoinKbn
'検索条件絞込み対応 2001/12/11 by yamamura --s

	rptServer.gbr030_KigyoCd = Session("wk_ComCD")
	if aglngTenpoCd <> "" then
		rptServer.gbr030_TenpoCd = aglngTenpoCd
	else
		rptServer.gbr030_TenpoCd = 0
	end if
'	if agstrSyainCd <> "" then
'		rptServer.gbr030_SyainCd = agstrSyainCd
'	end if
	if agstrSyainCd <> "" then
		rptServer.gbr030_SyainCd = agstrSyainCd
	else
		rptServer.gbr030_SyainCd = 0
	end if
	rptServer.gbr030_Nengetu = agstrNengetu
	rptServer.gbr030_NengetuDo = Getudo
	rptServer.gbr030_NengetuDoPA = GetudoPA
	if agstrSyainCd <> "" then
		rptserver.gbr030_Flg = 1
	else
		rptserver.gbr030_Flg = 0
	end if
	'***** INS -S-
	rptServer.gbr030_Hasu    = aglngHasu
	'***** INS -E-
	
	
	'★★★★★★★★★2002/02/04
	rptServer.gbr030_TankaKaishi = apstrTankaKaishi
	'★★★★★★★★★単価開始文字列(店舗CD(4),単価CD(2),開始時間(5))
	
	rptServer.SQL = xstr
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/01 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "必要なデータがありませんでした"
		case 1
			apstrMsg = "検索データはありませんでした"
		case 2
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
		case 4
			apstrMsg = "対象となる社員がいません"
		case 5
			apstrMsg = "単価時間が設定されていません"
		case 25
			apstrMsg = "締日が設定されていません"
	end select
	
	if apintError<> 2 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSystemDate)
		end if
	end if
	
	'HTML作成
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="CommandRedrawOK()">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub

function afChkOuen()
	dim Tstr
	afChkOuen = true
	
	Tstr = "select 店舗CD from B_応援F where 企業CD =" & aglngKigyoCd & " " _
		 & "and 年月日 = '" & agstrNengetu & "' "
	if agstrSyainCd <> "" then
		Tstr = Tstr & "and 社員CD = " & agstrSyainCd & " "
    end if
    if aglngTenpoCd <> "" then
		Tstr = Tstr  & "and 店舗CD = " & aglngTenpoCd
    end if
	objRS.Open Tstr,objConn
	if objRS.eof or objRS.bof then
		afChkOuen = false
	else
		do until objrs.eof
		aglngTenpoCd = objrs("店舗CD")
			objrs.movenext
		loop
	end if
end function
%>
