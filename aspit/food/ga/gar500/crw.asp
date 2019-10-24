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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%
Dim agstrTenpoData			'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF				'対象日FROM
Dim agstrDateT				'対象日TO
Dim agstrHeader				'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo		'店舗ｺｰﾄﾞSQL用

Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrTenpoData			'店舗選択ﾃﾞｰﾀ

Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ

Dim GoukeiFLG				'複数企業の決算日が異なるかの判断フラグ
Dim bkSelKigyoCd			'退避企業コード(複数企業の決算日が異なるかの判断用)
Dim bkDateF					'退避対象日FROM(複数企業の決算日が異なるかの判断用)

Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintTenpoCnt			'店舗ｶｳﾝﾄ
Dim apintTenpoData          '店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apintLen				'レングス
Dim apstrTenpo				'店舗ＣＤ格納領域
Dim apintIdx				'添字
Dim apstrSQL				'ＳＱＬ
Dim apstrSQL_GOKE			'合計用ＳＱＬ

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoKigyo()		'表示対象企業
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	Dim apintError			'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD
	apstrTenpoData   = Request("selTenpoList")		'選択店舗
	GoukeiFLG = 0									'全企業の決算日の比較用フラグ

	'DB接続
	if cfConnectDatabase = false then exit sub
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if

	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_企業修正"
    xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
    xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	if left(apstrTenpoData,8)<>"NOSELECT" then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	end if
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " GROUP BY 企業CD) M_店舗 "
	xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'取得した企業分繰り返す
	for xIdx=0 to xCnt-1
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		
		'企業毎の決算日付算出
		if afGetHiduke<>SQL_SUCCESS then	
			call asErrorHTML(SQL_NG)
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			Exit Sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'企業毎の店舗稼動データの抽出
		if Not(afGetTenpoData()) then
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			Exit Sub
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'全企業の決算日の比較：異なれば総合計は出さない
		if ubound(xTaisyoKigyo) > 1 then	'2企業以上の場合
			if xIdx = 0 then	'1件目の初期値格納
				bkSelKigyoCd = apstrSelKigyoCd
				bkDateF = agstrDateF
			end if
			if clng(bkSelKigyoCd) <> clng(apstrSelKigyoCd) then
				if bkDateF <> agstrDateF then
					GoukeiFLG = 1
				end if
			end if
		end if
	next

	'「選択無し」が選択されたときのみ合計を表示する
	if LEFT(apstrTenpoData,8) = "NOSELECT" then
		'複数企業での決算日が異なるか
		if GoukeiFLG = 1 then	'異なる
			apintGoukeiFLG = 0
		else					'同一
			apintGoukeiFLG = 1
		end if
	else
		apintGoukeiFLG = 0
	end if

	'レポート作成
	if afOpenRpt=false then				'ﾚﾎﾟｰﾄ表示
		call asErrorHTML(SQL_NG)
	end if

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrHikaku 			'累計対象日
	Dim apintYear 				'年
	Dim apintMonth 				'月

	afGetHiduke = SQL_NG

	apintYear  = Request("TaisyoYear")
	apintMonth = right("00" & Request("TaisyoMonth"),2)

	apstrHikaku = apintyear & "/" & apintMonth
	call csGetGetudoDate(apstrHikaku,apstrKessanD,apintGetudoFlg,agstrDateF,agstrDateT)
	
	'ﾍｯﾀﾞ
	agstrHeader = apintYear & " 年 " & apintMonth & " 月度" 
'	agstrHeader = agstrHeader & "　　" & _
'			  left(agstrDateF,4) & "年" & _
'			  mid(agstrDateF,6,2) & "月" & _
'			  right("00" & agstrDateF,2) & "日" & _
'			  " ～ " & _
'			  left(agstrDateT,4) & "年" & _
'			  mid(agstrDateT,6,2) & "月" & _
'			  right(agstrDateT,2) & "日"

	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
function afGetTenpoData()
'************************************************************************
'*  関数名　　: afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSQL		'SQL文

	afGetTenpoData = false

	'店舗コンボの選択値から対象店舗CD(FC版なので企業CDと合成)を配列にばらす
	apintTenpoData	= replace(Request("selTenpoList")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	'「選択無し」または空値は0で初期化
	if apintTenpoData="" or LEFT(apintTenpoData,8)="NOSELECT" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)="0"
	end if

	'SQL条件句用の対象店舗CD(企業CDと合成)の連結
	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & agstrTenpoData(apintIdx)
	next

	'「選択無し」が選択された場合、対象店舗(企業店舗合成CD)を変数にセット
	if agstrTenpoData(0) = "0" then
		apintTenpoCnt = Request("hidTenpoCnt")
		agstrMeisaiTenpo = Request("hidTenpoData")	'kensaku.aspの店舗コンボデータ抽出時に生成した連結店舗CD(全て)
	else
		apintTenpoCnt = clng(ubound(agstrTenpoData)) + 1
	end if
	
	'終了年月日
	if agstrDateT >= apstrSystemDate then
'		agstrDateT = apstrSystemDate
	end if

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	'帳票用データ抽出 → ワークテーブルへINSERT
	xSQL = "INSERT INTO WA_FC店舗稼動状況表( "
	xSQL = xSQL & "企業CD,企業名称,SESSIONID,作成日時, "
	xSQL = xSQL & "売上日,曜日区分,天候,純売上,組数,客数,実労働時間, "
	xSQL = xSQL & "店舗CD,店舗名称,坪数,席数,FCKEY,開始日,終了日) "

	xSQL = xSQL & "SELECT '" & apstrSelKigyoCd & "','" & apstrSelKigyoNm & "', "
	xSQL = xSQL & " '" & apstrSessionID & "','" & apstrSystemDate & "', "
	xSQL = xSQL & " A_日別売上F.売上日,A_日別売上F.曜日区分, "
	xSQL = xSQL & " A_日別売上F.天候,A_日別売上F.純売上, "
	xSQL = xSQL & " A_日別売上F.組数,A_日別売上F.客数, "
	xSQL = xSQL & " B_WK日別実働時間F.実労働時間, "
	xSQL = xSQL & " M_店舗.店舗CD,M_店舗.店舗名称, "
	xSQL = xSQL & " M_店舗.坪数,M_店舗.席数, "
	xSQL = xSQL & " RIGHT('00000000'+CONVERT(VARCHAR,A_日別売上F.企業CD),8)+RIGHT('0000'+CONVERT(VARCHAR,A_日別売上F.店舗CD),4), "
	xSQL = xSQL & " '" & agstrDateF & "', "
	xSQL = xSQL & " '" & agstrDateT & "' " 
	xSQL = xSQL & "FROM ((A_日別売上F INNER JOIN "

	'店舗絞込み(ｻﾌﾞｸｴﾘ)
    xSQL = xSQL & " (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	if left(apstrTenpoData,8)<>"NOSELECT" then
		xSQL = xSQL & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('0000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	end if
	xSQL = xSQL & " AND 企業CD=" & apstrSelKigyoCd & " AND 店舗区分=0) AS M_店舗 "

	xSQL = xSQL & "ON (A_日別売上F.企業CD = M_店舗.企業CD AND A_日別売上F.店舗CD = M_店舗.店舗CD)) "
	xSQL = xSQL & "LEFT JOIN "
	xSQL = xSQL & " (SELECT VA_日別実働時間.企業CD,VA_日別実働時間.年月日,"
	xSQL = xSQL & "   VA_日別実働時間.店舗CD,SUM(VA_日別実働時間.実労働時間) AS 実労働時間 "
	xSQL = xSQL & "  FROM VA_日別実働時間 "
	xSQL = xSQL & "  GROUP BY VA_日別実働時間.企業CD,VA_日別実働時間.年月日,VA_日別実働時間.店舗CD) "
	xSQL = xSQL & " AS B_WK日別実働時間F ON "
	xSQL = xSQL & " (A_日別売上F.企業CD = B_WK日別実働時間F.企業CD "
	xSQL = xSQL & "  AND A_日別売上F.店舗CD = B_WK日別実働時間F.店舗CD "
	xSQL = xSQL & "  AND A_日別売上F.売上日 = B_WK日別実働時間F.年月日)) "
	xSQL = xSQL & "WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd & " "
	xSQL = xSQL & "AND A_日別売上F.売上日 >= '" & agstrDateF & "' "
	xSQL = xSQL & "AND A_日別売上F.売上日 <= '" & agstrDateT & "' " 

	'店舗選択なしの場合、対象店舗を自動設定
	apstrTenpo = 0
	if len(agstrMeisaiTenpo) <> 0 then
		apintLen = cint(len(agstrMeisaiTenpo))
		apintIdx = 0
		xSQL = xSQL & " AND A_日別売上F.店舗CD IN ("
		do until apintIdx = apintLen
			apintIdx = apintIdx + 12
			apstrTenpo = left(agstrMeisaiTenpo,apintIdx)
			if apintIdx <> 12 then
				apstrTenpo = right(apstrTenpo,12)
			end if
			if clng(left(apstrTenpo,8))=clng(apstrSelKigyoCd) then
				xSQL = xSQL & clng(right(apstrTenpo,4)) & ","
			end if
		loop
		xSQL = left(xSQL,len(xSQL)-1)	'最後のカンママット 
		xSQL = xSQL & ") "
	end if
	xSQL = xSQL & "ORDER BY A_日別売上F.店舗CD,A_日別売上F.売上日"
    
	if cfExecSql(xSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	afGetTenpoData = true
	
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数

	'ワークテーブルのデータをレポートへ渡す
	'---*---*---通　常---*---*---
	apstrSQL = "SELECT "
	apstrSQL = apstrSQL & " 企業CD,企業名称, "
	apstrSQL = apstrSQL & " 売上日,曜日区分, "
	apstrSQL = apstrSQL & " 天候,純売上, "
	apstrSQL = apstrSQL & " 組数,客数, "
	apstrSQL = apstrSQL & " 実労働時間, "
	apstrSQL = apstrSQL & " 店舗CD,店舗名称, "
	apstrSQL = apstrSQL & " 坪数,席数, "
	apstrSQL = apstrSQL & " 開始日,終了日 "
	apstrSQL = apstrSQL & "FROM WA_FC店舗稼動状況表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID = '" &apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSystemDate & "' "
	apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,売上日"

	xResult = cfMkArraySearchData(apstrSQL,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	end select	

	'---*---*---総合計---*---*---
	if  apintGoukeiFLG = 1 then
		apstrSQL_GOKE = "SELECT "
		apstrSQL_GOKE = apstrSQL_GOKE & " 売上日,MIN(曜日区分) AS 曜日区分, "
		apstrSQL_GOKE = apstrSQL_GOKE & " SUM(純売上) AS 純売上, "
		apstrSQL_GOKE = apstrSQL_GOKE & " SUM(組数) AS 組数,SUM(客数) AS 客数, "
		apstrSQL_GOKE = apstrSQL_GOKE & " SUM(実労働時間) AS 実労働時間, "
		apstrSQL_GOKE = apstrSQL_GOKE & " SUM(坪数) AS 坪数,SUM(席数) AS 席数, "
		apstrSQL_GOKE = apstrSQL_GOKE & " MIN(開始日),MIN(終了日) "
		apstrSQL_GOKE = apstrSQL_GOKE & "FROM WA_FC店舗稼動状況表 "
		apstrSQL_GOKE = apstrSQL_GOKE & "WHERE SESSIONID = '" &apstrSessionID & "' "
		apstrSQL_GOKE = apstrSQL_GOKE & "AND 作成日時 = '" & apstrSystemDate & "' "
		apstrSQL_GOKE = apstrSQL_GOKE & "GROUP BY 売上日 "
		apstrSQL_GOKE = apstrSQL_GOKE & "ORDER BY 売上日 "
	end if

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	
	Set rptServer = CreateObject(AR_GAR220 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_GAR220)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日)
	rptServer.PagePtn             = Request("hidPage")
	rptServer.DatePtn             = Request("hidDate")
	rptServer.timePtn             = Request("hidTime")
	rptServer.SessionId           = SESSION.SessionID
	rptServer.RecordTime		  = apstrSystemDate
	
	rptServer.gar220_KigyoCD      = Session("Wk_ComCd")
	rptServer.gar220_KigyoNM      = Session("wk_ComName") & "GAR500"	'通常版と帳票DLL共通の為、起動元識別子として付加
	rptServer.gar220_TaisyoYM     = agstrHeader			'帳票ヘッダに表示する対象期間文言(GAR500からは年度のみ渡す)
	rptServer.gar220_DateF        = agstrDateF			'対象開始日(決算日の異なる複数企業が対象の場合は無意味)
	rptServer.gar220_DateT        = agstrDateT			'対象終了日(決算日の異なる複数企業が対象の場合は無意味)
	rptServer.gar220_SQL_Goke	  = apstrSQL_GOKE		'総合計ページに適用するSELECT文
	rptServer.SQL                 = apstrSQL
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSystemDate)
	end if

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

	If  bRunSuccess  Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = SQL_SUCCESS

end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	case ELSE
		apstrMsg = "WKテーブルの作成に失敗しました"
	end select

	if cint(apintError)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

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
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
