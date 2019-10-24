<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  関数名　　: crw.asp() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城		
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
<%
Dim agintKigyoCd		'企業CD
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrSyonichi		'週の初日
Dim agstrSaisyubi		'週最終日
Dim agstrNensyoSyu		'年度の初月
Dim agstrSyuCD
Dim agstrSyuHani
Dim agvalTblData()
Dim agvalTblCnt

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrTemp

	'セッションチェック
	if not cfSessionChk then exit sub

	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agstrSyonichi	= Request("hidSyonichi")
	agstrSaisyubi   = request("hidMatubi")
	agstrNensyoSyu  = request("hidNenSyonichi")
	agstrSyuCD		= request("Taisho_Year") & request("Taisyo_Syu")
	agstrSyuHani	= request("hidSyuHani")
		
	call afGetData

end sub

sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apstrDate
Dim apstrZensyu
Dim apstrKonsyu

	apstrDate = format(agstrNensyoSyu,"yyyymmdd")
	
	do until apstrDate >= format(agstrSaisyubi,"yyyymmdd")
		
		if apstrDate <> format(agstrNensyoSyu,"yyyymmdd") then
			apstrDate = left(apstrDate,4) & "/" & mid(apstrDate,5,2) & "/" & mid(apstrDate,7,2)
			apstrDate = format(apstrDate,"yyyy/mm/dd")
			apstrZensyu = apstrZensyu & " or "
			apstrKonsyu = apstrKonsyu & " or "
			agstrSQL = agstrSQL & " union "
		else
			apstrZensyu = "("
			apstrKonsyu = "("
			apstrDate = format(agstrNensyoSyu,"yyyy/mm/dd")
		end if
		
		apstrZensyu = apstrZensyu & "年月日 = '" & format(dateadd("d",-1,apstrDate),"yyyy/mm/dd") & "'"
		apstrKonsyu = apstrKonsyu & "年月日 = '" & format(dateadd("d",6,apstrDate),"yyyy/mm/dd") & "'"
	
		apstrDate = format(dateadd("d",7,apstrDate),"yyyymmdd")
		
		if apstrDate >= format(agstrSaisyubi,"yyyymmdd") then
			apstrZensyu = apstrZensyu & ")"
			apstrKonsyu = apstrKonsyu & ")"
		end if
	loop
	
	
	'該当データチェック
	if Request("rdobetu") = 0 then
		agstrsql = "select M_業態.業態CD,M_業態.業態名称"
	else
		agstrsql = "select M_地区.地区CD,M_地区.地区名称"
	end if
	agstrSQL = agstrSQL & ",M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称"
	agstrSQL = agstrSQL & ",case when A_日別売上F.純売上 is null then 0 else A_日別売上F.純売上 end as 純売上"
	agstrSQL = agstrSQL & ",case when A_日別売上累計F.純売上 is null then 0 else A_日別売上累計F.純売上 end as 純売上累計"
	agstrSQL = agstrSQL & ",case when G_棚卸前週F.棚卸金額 is null then 0 else G_棚卸前週F.棚卸金額 end as 前週棚卸金額"
	agstrSQl = agstrSQL & ",case when G_棚卸今週F.棚卸金額 is null then 0 else G_棚卸今週F.棚卸金額 end as 今週棚卸金額"
	agstrSQL = agstrSQL & ",case when S_仕入伝票HF.仕入金額 is null then 0 else S_仕入伝票HF.仕入金額 end as 伝票合計金額"
	agstrSQL = agstrSQL & ",case when S_仕入伝票累計HF.仕入金額 is null then 0 else S_仕入伝票累計HF.仕入金額 end as 伝票合計金額累計"
	
	agstrSQL = agstrSQL & " from M_店舗 "
	'日別売上
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,sum(純売上) as 純売上 from A_日別売上F"
	agstrSQL = agstrSQL & " where 週CD = '" & agstrSyuCD & "' 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD,週CD) as A_日別売上F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = A_日別売上F.企業CD "
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = A_日別売上F.店舗CD "
	'日別売上累計
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,Sum(純売上) as 純売上 from A_日別売上F"
	agstrSQL = agstrSQL & " where 売上日 >= '" & format(agstrNensyoSyu,"yyyy/mm/dd") & "' and 売上日 <= '" & format(agstrSaisyubi,"yyyy/mm/dd") & "' "
	agstrSQL = agstrSQL & " and 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD) as A_日別売上累計F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = A_日別売上累計F.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = A_日別売上累計F.店舗CD"
	'棚卸前週
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,Sum(棚卸金額) as 棚卸金額 from G_棚卸F"
	agstrSQL = agstrSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrSQL = agstrSQL & " inner join M_大分類 "
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_科目.科目CD = M_大分類.科目CD"			
	agstrSQL = agstrSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrSQL = agstrSQL & " on G_棚卸F.企業CD = M_企業食材.code "
	agstrSQL = agstrSQL & " and G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
	agstrSQL = agstrSQL & " where 年月日 = '" & format(dateadd("d",-1,agstrSyonichi),"yyyy/mm/dd") & "' "
	agstrSQL = agstrSQL & " and 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD) as G_棚卸前週F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = G_棚卸前週F.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = G_棚卸前週F.店舗CD"
	'棚卸今週
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,Sum(棚卸金額) as 棚卸金額 from G_棚卸F"
	agstrSQL = agstrSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrSQL = agstrSQL & " inner join M_大分類 "
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_科目.科目CD = M_大分類.科目CD"			
	agstrSQL = agstrSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrSQL = agstrSQL & " on G_棚卸F.企業CD = M_企業食材.code "
	agstrSQL = agstrSQL & " and G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
	agstrSQL = agstrSQL & " where 年月日 = '" & format(dateadd("d",6,agstrSyonichi),"yyyy/mm/dd") & "' "
	agstrSQL = agstrSQL & " and 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD) as G_棚卸今週F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = G_棚卸今週F.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = G_棚卸今週F.店舗CD"
	'仕入伝票
	agstrSQL = agstrSQL & " left join (select 仕入伝票.企業CD,仕入伝票.店舗CD,sum(伝票合計金額) as 仕入金額 "
	agstrSQL = agstrSQL & " from (select * from S_仕入伝票HF union select * from BK_仕入伝票HF) as 仕入伝票 "	
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = 仕入伝票.企業CD "
	agstrSQL = agstrSQL & " and 仕入伝票.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & " where 精算仕入日 >= '" & format(agstrSyonichi,"yyyy/mm/dd") & "' and 精算仕入日 <= '" & format(agstrSaisyubi,"yyyy/mm/dd") & "'"
	agstrSQL = agstrSQL & " and 仕入伝票.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 仕入伝票.企業CD,仕入伝票.店舗CD) as S_仕入伝票HF on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = S_仕入伝票HF.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = S_仕入伝票HF.店舗CD"
	
		
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,sum(仕入金額) as 仕入金額 from ("
	agstrSQL = agstrSQL & " select M_店舗.企業CD,M_店舗.店舗CD"
	agstrSQL = agstrSQL & ",(G_棚卸前週F.棚卸金額 + 仕入金額 - G_棚卸今週F.棚卸金額) as 仕入金額 "
	agstrSQL = agstrSQL & " from M_店舗 "
	'棚卸前週累計
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,Sum(棚卸金額) as 棚卸金額 from G_棚卸F"
	agstrSQL = agstrSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrSQL = agstrSQL & " inner join M_大分類 "
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_科目.科目CD = M_大分類.科目CD"			
	agstrSQL = agstrSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrSQL = agstrSQL & " on G_棚卸F.企業CD = M_企業食材.code "
	agstrSQL = agstrSQL & " and G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
	agstrSQL = agstrSQL & " where "
	agstrSQL = agstrSQL & apstrZensyu
	agstrSQL = agstrSQL & " and 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD) as G_棚卸前週F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = G_棚卸前週F.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = G_棚卸前週F.店舗CD"
	'棚卸今週累計
	agstrSQL = agstrSQL & " left join (select 企業CD,店舗CD,Sum(棚卸金額) as 棚卸金額 from G_棚卸F"
	agstrSQL = agstrSQL & " inner join (select M_企業食材.企業CD as code,M_企業食材.企業食材CD,M_企業食材.大分類CD from M_企業食材 "
	agstrSQL = agstrSQL & " inner join M_大分類 "
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_科目.科目CD = M_大分類.科目CD"			
	agstrSQL = agstrSQL & " on M_企業食材.企業CD = M_大分類.企業CD "
	agstrSQL = agstrSQL & " and M_企業食材.大分類CD = M_大分類.大分類CD) as M_企業食材 "
	agstrSQL = agstrSQL & " on G_棚卸F.企業CD = M_企業食材.code "
	agstrSQL = agstrSQL & " and G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
	agstrSQL = agstrSQL & " where "
	agstrSQL = agstrSQL & apstrKonsyu
	agstrSQL = agstrSQL & " and 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 企業CD,店舗CD) as G_棚卸今週F on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = G_棚卸今週F.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = G_棚卸今週F.店舗CD"
	'仕入伝票累計
	agstrSQL = agstrSQL & " left join (select 仕入伝票.企業CD,仕入伝票.店舗CD,sum(伝票合計金額) as 仕入金額 "
	agstrSQL = agstrSQL & " from (select * from S_仕入伝票HF union select * from BK_仕入伝票HF) as 仕入伝票 "	
	agstrSQL = agstrSQL & " inner join (select * from M_科目 where 経費区分 = 2) as M_科目 on"
	agstrSQL = agstrSQL & " M_科目.企業CD = 仕入伝票.企業CD "
	agstrSQL = agstrSQL & " and 仕入伝票.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & " where 精算仕入日 >= '" & format(agstrNensyoSyu,"yyyy/mm/dd") & "' and 精算仕入日 <= '" & format(agstrSaisyubi,"yyyy/mm/dd") & "'"
	agstrSQL = agstrSQL & " and M_店舗.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " group by 仕入伝票.企業CD,仕入伝票.店舗CD) as S_仕入伝票累計HF on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = S_仕入伝票累計HF.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = S_仕入伝票累計HF.店舗CD"
	agstrSQL = agstrSQL & " ) as 仕入伝票"
	agstrSQL = agstrSQL & " group by 仕入伝票.企業CD,仕入伝票.店舗CD) as S_仕入伝票累計HF on"
	agstrSQL = agstrSQL & " M_店舗.企業CD = S_仕入伝票累計HF.企業CD"
	agstrSQL = agstrSQL & " and M_店舗.店舗Cd = S_仕入伝票累計HF.店舗CD"
			
			
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " left join M_業態 on"
		agstrsql = agstrsql & " M_店舗.企業CD = M_業態.企業CD"
		agstrsql = agstrsql & " and M_店舗.業態CD = M_業態.業態CD"
	else
		agstrsql = agstrsql & " left join M_地区 on"
		agstrsql = agstrsql & " M_店舗.企業CD = M_地区.企業CD"
		agstrsql = agstrsql & " and M_店舗.地区CD = M_地区.地区CD"
	end if
	
	agstrSQL = agstrSQL & " where M_店舗.企業CD = " & agintKigyoCd 
	agstrSQL = agstrSQL & " and M_店舗.店舗区分 = 0"
	agstrsql = agstrsql & " order by "
	if Request("rdobetu") = 0 then
		agstrsql = agstrsql & " M_業態.業態CD"
	else
		agstrsql = agstrsql & " M_地区.地区CD"
	end if
	agstrsql = agstrsql & ",M_店舗.店舗CD"
	
	'検索データの取得
	select case cfMkArraySearchData(agstrSQL,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください")
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("検索データはありませんでした")
	case SQL_SUCCESS
	'検索データあり
		call afOpenRpt
	end select


end sub

sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************


	'①データベース接続
	call cfConnectDatabase
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GFR100 & ".ReportServer")
			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GFR100)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH
		
	rptServer.SQL = agstrSQL

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")

	rptServer.gfr100_KigyoCd = agintKigyoCd
	rptServer.gfr100_KigyoNm = Session("wk_ComName")	
	rptServer.gfr100_Taisyobi = left(agstrSyuCD,4) & "年度 " & right(agstrSyuCD,2) & "週　" & agstrSyuHani
	rptServer.gfr100_Betu = Request("rdobetu")
	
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

    '③データベース接続解除
	call cfCloseDatabase

	
end sub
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
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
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
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

