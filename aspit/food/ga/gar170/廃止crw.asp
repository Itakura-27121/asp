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
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim agintJyoken					'検索条件
Dim agstrTenponm				'店舗名
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim agintPrevTani				'ﾌﾟﾚﾋﾞｭｰ単位
Dim agstrRankValue				'選択ﾗﾝｸ
Dim agstrSql					'SQL文

Dim agintEditFlg				'検索結果表示方法

Dim ystr
const apintTHISYEAR = 0
const apintLASTYEAR = 1

Dim agstrRank()					'ABCﾗﾝｸ格納用
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
	Dim apstrDateF_Last	'前年度対象期間開始日
	Dim apstrDateT_Last	'前年度対象期間終了日

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()
		
	'企業CD
	aglngKigyoCd	= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort       = Request("rdoSort")
	'表示単位
	agintPrevTani   = Request("rdoPrevTani")
	'選択ﾗﾝｸ
	agstrRankValue  = Request("selRankList")
	'検索条件
	agintJyoken     = Request("rdoJyoken")
	'検索結果表示方法	
	agintEditFlg    = Request("hidEditFlg")	
		
	for apintIndex = 1 to 2
		Select Case apintIndex
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Case 1
			if (afGetHiduke=false) then
				call asErrorHTML
				exit sub
			end if
		'検索結果表示
		Case 2
			if (afOpenRpt=false) then
				call asErrorHTML
				exit sub
			end if
		End Select
	next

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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apstrDay				'WK
	Dim apstrHikakuF			'累計対象日FROM
	Dim apstrHikakuT			'累計対象日TO
	Dim apintCount				'対象日FROM～TOの間
	Dim apintYearF				'年
	Dim apintMonthF				'月
	Dim apintDateF				'日
	Dim apintYearT				'年
	Dim apintMonthT				'月
	Dim apintDateT				'日
	Dim apstrSql
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apintNendoFlg
	Dim apintGetudoFlg
	Dim apstrDateFF
	Dim apstrDateTF
	Dim apstrDateFT
	Dim apstrDateTT
	dim apstrHikakuRuikeiF
	dim apstrHikakuRuikeiT
	Dim apintF	
	Dim apintT	

	afGetHiduke = false
	
	apstrSql = "select 月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ from M_企業 where 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	apintNendoFlg  = apstrData(1,0)
	apintGetudoFlg = apstrData(0,0)
		
	apintYearF  = Request("TaisyoFrom_Year")
	apintMonthF = right("00" & Request("TaisyoFrom_Month"),2)
	apintDateF  = right("00" & Request("TaisyoFrom_Day"),2)
	apintYearT  = Request("TaisyoTo_Year")
	apintMonthT = right("00" & Request("TaisyoTo_Month"),2)
	apintDateT  = right("00" & Request("TaisyoTo_Day"),2)

	'決算月・決算日を抽出
	apstrKessanD = Request("hidKessanD")
	apstrKessanM = Request("hidKessanM")
	
	Select Case agintJyoken
	'年度指定
	Case "1"
	call csChangeNendo(apintYearF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
	call csChangeNendo(apintYearT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
	
	'対象期間FROM
	agstrDateF = left(apstrDateFF,7) ' apintYearF
		
	'対象期間TO
	agstrDateT = left(apstrDateTT,7) ' apintYearT 
		
	'ﾍｯﾀﾞ
	agstrHeader = "対象年： " & left(apintYearF,4) & "年度" & _
				  " ～ " & left(apintYearT,4) & "年度" & _
				  "　　" & _
				  left(apstrDateFF,4) & "年" & _
				  mid(apstrDateFF,6,2) & "月" & _
				  right(apstrDateFF,2) & "日" & _
				  " ～ " & _
				  left(apstrDateTT,4) & "年" & _
				  mid(apstrDateTT,6,2) & "月" & _
				  right(apstrDateTT,2) & "日" 
		
	'月度指定
	Case "2"
		apstrHikakuF = apintyearF & "/" & apintMonthF
		apstrHikakuT = apintYearT & "/" & apintMonthT
		call csChangeGetudo(apstrHikakuF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
		call csChangeGetudo(apstrHikakuT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
		
		'対象期間FROM
		agstrDateF = apintyearF & "/" & apintMonthF
		'対象期間TO
		agstrDateT = apintyearT & "/" & apintMonthT

		'ﾍｯﾀﾞ
		agstrHeader = "対象月： " & _
					  apintYearF & "年" & apintMonthF & "月度" & _
					  " ～ " & _ 
					  apintYearT & "年" & apintMonthT & "月度"
		
		'年をまたぐとき			  
		if apstrKessanD <> "99" and mid(apstrDateFF,6,2) = "12" then	
			'開始年のとき
			if apintNendoFlg = "0" then
				apintF = 0
				apintT = 1
			else
			'終了年のとき
				apintF = -1
				apintT = 0
			end if	
		else
			'またがないときは何も足さない
			apintF = 0
			apintT = 0
		end if		
		agstrHeader = agstrHeader & _
					  "　　" & _
					  left(apintYearF + apintF,4) & "年" & _
				 	  mid(apstrDateFF,6,2) & "月" & _
					  right("00" & apstrDateFF,2) & "日" & _
					  " ～ " & _
					  left(apintYearT + apintT,4) & "年" & _
					  mid(apstrDateTT,6,2) & "月" & _
					  right(apstrDateTT,2) & "日"
					  
	'日指定
	Case "3"
		'対象日FROM
		agstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'対象日TO
		agstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		'ﾍｯﾀﾞ
		'期間が1日の場合は、From,To表示しない
		if agstrDateF = agstrDateT then
			agstrHeader = "対象日： " & left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日"
		else
			agstrHeader = "対象日：" & left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  left(agstrDateT,4) & "年" & _
						  mid(agstrDateT,6,2) & "月" & _
						  right(agstrDateT,2) & "日"
		end if

	End Select

	afGetHiduke = true

end Function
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
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSuryo				'数量
Dim apstrSuryoS
Dim apstrUriage				'売上金額
Dim apstrUriageS
Dim apstrGenka				'原価金額
Dim apstrGenkaS
Dim apstrArari				'粗利
Dim apstrArariS
Dim apstrKosei				'構成比計算用合計値（売上金額or数量or粗利）						
Dim apstrKoseiS				

Dim n
Dim i
Dim tenpo
Dim tenponm
Dim tenki
Dim youbi
Dim tenpoH
dim apstrSql				'検索SQL文
Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ

	afOpenRpt = false

'------------------------------------------------------------------------	
'該当範囲の全ﾗﾝｸをWKﾃｰﾌﾞﾙに登録
'------------------------------------------------------------------------	
	'作成日時ｾｯﾄ
	agstrSysDate = cfSetDatetime()

	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	apintGoukeiFLG = 0
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
		if apstrSelTenpo_Array(0) = "0" then
			agstrMeisaiTenpo = "NOSELECT"
			apintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
		end if	
	end if

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'PA_ABCD分析
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PA_ABCD分析"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)						  '戻り値
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyoCd)			  '企業CD
		.Parameters.Append .CreateParameter("Jyoken",3,1,,agintJyoken)				  '検索条件
		.Parameters.Append .CreateParameter("vcrTaisyobi_From",200,1,10,agstrDateF)	  '対象日From
		.Parameters.Append .CreateParameter("vcrTaisyobi_To",200,1,10,agstrDateT)	  '対象日To
		.Parameters.Append .CreateParameter("TenpoCdData",200,1,800,agstrMeisaiTenpo) '店舗ﾃﾞｰﾀ
		.Parameters.Append .CreateParameter("GokeiFlg",3,1,,apintGoukeiFLG)			  '総合計の有無
		.Parameters.Append .CreateParameter("SessionID",200,1,20,SESSION.SessionID)	  'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("SakuseiYMD",200,1,19,agstrSysDate)		  '作成日時

		'実行
		.Execute

	End With
		
	'ｴﾗｰｺｰﾄﾞｾｯﾄ
	apintErr = apobjCommand.Parameters("Return_Value").value
	
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

	if apintErr=0 and apintErr<>"" then
		agintError = 0
	else
		if apintErr="" then
			agintError = 99
		else
			agintError = apintErr
		end if
		exit function
	end if
	
	'SQL文作成
	apstrSql = afMakeSql()	

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase

    objRS.Open apstrSql,objConn
    
    if objRS.eof or objRS.bof then	'該当データ無し
		objRs.close			  
		call cfCloseDatabase  '接続解除
		agintError = SQL_DATA_NONE
		exit function
	else
		if agintJyoken = "3" then
			if agstrDateF = agstrDateT then
				youbi = weekdayname(objrs("曜日区分"),true)
				agstrHeader = agstrHeader & " (" & youbi & ")" 
			end if
		end if
	end if
	objRs.close

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
	'ABCランク取得
	if (afGetRank=false) then
		call asErrorHTML
		exit function
	end if
	
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GAR170 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	rptServer.SQL = ""
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_gar170)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・SQL・合計SQL・指定ﾗﾝｸ)
	rptServer.PagePtn             = Request("hidPage")
	rptServer.DatePtn             = Request("hidDate")
	rptServer.timePtn             = Request("hidTime")
	rptServer.SessionId           = SESSION.SessionID
	rptServer.RecordTime		  = agstrSysDate
	rptServer.gar170_KigyoCD      = aglngKigyoCd
	rptServer.gar170_KigyoNM      = Session("wk_ComName")
	rptServer.gar170_Taisyobi     = agstrHeader
	rptServer.gar170_Sort         = agintsort
	rptServer.gar170_RankA        = agstrRank(0,0)
	rptServer.gar170_RankB        = agstrRank(1,0)
	rptServer.gar170_RankValue    = agstrRankValue
	rptServer.gar170_SQL_GK		  = ystr
	rptServer.SQL                 = apstrSql
		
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

	afOpenRpt = true

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 111
			apstrMsg = "売上基本マスタに必要なデータが存在しませんでした"
		case 222
			apstrMsg = "WKテーブルの作成に失敗しました"
		case ELSE
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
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

<%
Function afMakeSql()
'************************************************************************
'*  関数名　　: Sub afMakeSql()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSql	'検索SQL文

	apstrSql = "Select 店舗CD,店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称" _
				& ",順位,数量,売上金額" _
				& ",原価金額" _
				& ",粗利" _
				& ",ABCDﾗﾝｸ " 

	if agintJyoken = "3" and agstrDateF = agstrDateT then
		'日指定で1日のときは天候と曜日区分を取得
		apstrSql = apstrSql & ",曜日区分,天候 "
	end if

	apstrSql = apstrSql & "FROM WA_ABCD分析 " _ 
			 & "WHERE " _
			 & "SESSIONID = '" & SESSION.SessionID & "' "  _
			 & "and 作成日時 = '" & agstrSysDate & "' " _
			 & "and 企業CD = " & aglngKigyoCd 

	if agstrRankValue = "NOSELECT" then
		apstrSql = apstrSql & " and ABCDﾗﾝｸ in ('A','B','C','D')"  
	else
		apstrSql = apstrSql & " and ABCDﾗﾝｸ = '" & agstrRankValue & "'"  
	end if

	apstrSql = apstrSql & " order by 店舗CD asc, " 

	select case agintsort 
	case 1	'昇順
		apstrSql = apstrSql & "ABCDﾗﾝｸ asc,粗利 desc,数量 desc" 
	case 2	'降順
		apstrSql = apstrSql & "ABCDﾗﾝｸ desc,粗利 asc,数量 asc" 
	end select			

	afMakeSql = apstrSql

end function
%>

<%
function afGetRank()
'************************************************************************
'*  関数名　　: function afGetRank() 
'*  版数　　　: 001
'*  機能概要　: ABCﾗﾝｸ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSql		'SQL文
Dim apintKensu		'取得件数

	afGetRank = false
	
	apstrSql = "SELECT ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本" & _
			   " WHERE 企業CD = " & aglngKigyoCd 
 
	Select Case cfMkArraySearchData(apstrSql,apintKensu,agstrRank,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select

	afGetRank = true

End function
%>
