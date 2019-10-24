<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim strWkSql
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
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim agintPrevTani				'ﾌﾟﾚﾋﾞｭｰ単位
Dim agintTenpoTani				'地区別・業態別
Dim agstrRankValue				'選択ﾗﾝｸ
Dim agstrSql					'SQL文

Dim agintEditFlg				'検索結果表示方法
Dim agintTenpoKbn
Dim agintTikuGyo
Dim agintCD
Dim agintCyouHyo

Dim ystr
const apintTHISYEAR = 0
const apintLASTYEAR = 1

Dim agstrRank()					'ABCﾗﾝｸ格納用
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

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
	Dim apintTenpoData	'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'企業CD
	aglngKigyoCd	= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort       = Request("rdoSort")
	'地区・業態単位
	agintTenpoTani   = Request("rdoTenpoTani")
	'表示単位
	agintPrevTani   = Request("rdoPrevTani")
	'選択ﾗﾝｸ
	agstrRankValue  = Request("selRankList")
	'検索条件
	agintJyoken     = Request("rdoJyoken")
	'検索結果表示方法	
	agintEditFlg    = Request("hidEditFlg")	
	
	'店舗区分
	agintTenpoKbn = request("hidTenpoKbn")
	if agintTenpoKbn = 1 then
		agintCD = request("selCD")
	end if

	'帳票選択
	select case agintTenpoTani
	case "1","2"
		agintCyouHyo = request("rdoList")
	case "3"
		agintCyouHyo = 1
	case "4"
		agintCyouHyo = 2
	end select
	
	'選択店舗ｾｯﾄ
	apintTenpoData	= replace(Request("selTenpo")," ","")
	if apintTenpoData="" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)=Request("hidTenpoData")
	else
		agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)
	end if
		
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
'*  更新履歴　: 2001/09/27 Ver 001 版数を001とする  by 中本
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
		'期間が1日の場合はFrom,To表示しない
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
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim tenpocnt

Dim apstrSuryo			'数量
Dim apstrSuryoS
Dim apstrUriage			'売上金額
Dim apstrUriageS
Dim apstrGenka			'原価金額
Dim apstrGenkaS
Dim apstrArari			'粗利
Dim apstrArariS

Dim apstrKosei			'構成比計算用合計値（売上金額or数量or粗利）						
Dim apstrKoseiS				

Dim n
Dim i
Dim tenpo
Dim tenponm
Dim tenki
Dim youbi
Dim tenpoH
dim apstrSql			'検索SQL文
Dim apintGoukeiFLG		'合計ﾌﾗｸﾞ

	afOpenRpt = false

	'ABCランク取得
	if (afGetRank=false) then
		call asErrorHTML
		exit function
	end if

	apstrSql = afMakeSql()	
	strWkSql = apstrSql

	'作成日時ｾｯﾄ
	apstrSysDate = cfSetDatetime()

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
				youbi = weekdayname(weekday(agstrDateT),true)
				agstrHeader = agstrHeader & " (" & youbi & ")" 
			end if
		end if
	end if
	objRs.close
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
'*************************************************************************************************

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GAR160 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	rptServer.SQL = ""
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_GAR160)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・表示単位・SQL・合計SQL・各項目合計値・各ランク)
	rptServer.PagePtn				= Request("hidPage")
	rptServer.DatePtn				= Request("hidDate")
	rptServer.timePtn				= Request("hidTime")
	rptServer.SessionId				= SESSION.SessionID
	rptServer.RecordTime			= apstrSysDate
	rptServer.gar160_KigyoCD		= aglngKigyoCd
	rptServer.gar160_KigyoNM		= Session("wk_ComName")
	rptServer.gar160_Taisyobi		= agstrHeader
	rptServer.gar160_Sort			= agintsort
	rptServer.gar160_TenpoTani		= agintTenpoTani
	rptServer.gar160_PrevTani		= agintPrevTani
	rptServer.gar160_RankA			= agstrRank(0,0)
	rptServer.gar160_RankB			= agstrRank(1,0)
	rptServer.gar160_RankValue		= agstrRankValue
	rptServer.gar160_SQL_GK			= agintCyouHyo
	rptServer.SQL					= apstrSql
		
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
'*  更新履歴　: 2001/09/27 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ

	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 3
			apstrMsg = "売上基本マスタに必要なデータが存在しませんでした"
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
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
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
Dim n
Dim i
Dim tenpo
Dim tenponm
Dim apintIdx
Dim apstrSql			'検索SQL文
Dim apstrFROM			'検索FROM句
Dim apstrSELECT			'検索SELECT句
Dim apstrWHERE			'検索WHERE句
Dim apstrGROUPBY 		'検索GROUPBY句
Dim apstrKomoku			'どの項目の構成比を求めるか
Dim apstrTaniNm			''業態'または'地区'
Dim apstrWhere2

	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIdx),4)
	next

	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
		Fnm = "A_日別ﾒﾆｭｰF"
	else
		Fnm = "A_月別ﾒﾆｭｰF"
	end if	
	
	'検索条件によって使用ﾌｧｲﾙを変更する
'	if agintTenpoTani = "1" then
'		apstrTaniNm = "地区"
'	else
'		apstrTaniNm = "業態"
'	end if	
	select case agintTenpoTani
	case "1"
		apstrTaniNm = "地区"
	case "2"
		apstrTaniNm = "業態"
	case else
		apstrTaniNm = ""
	end select
	
	select case agintSort
	case 1
		apstrKomoku = "売価金額"
	case 2
		apstrKomoku = "数量"
	case else
		apstrKomoku = "粗利"
	end select 

'------------------------------------------------------------------------------------------
'SELECT句作成 
'------------------------------------------------------------------------------------------
	apstrSELECT = "Select " 
'	if apGKflg <> 1 then
	if (agintTenpoTani="1" or agintTenpoTani="2") then	'出力単位が地区別または業態別の場合
		apstrSELECT = apstrSELECT & " M_" & apstrTaniNm & "." & apstrTaniNm & "CD,M_" & apstrTaniNm & "." & apstrTaniNm & "名称," 
	end if

'	if apGKflg = 0 then
	if (agintCyouHyo="1") then	'明細のみの場合
		apstrSELECT = apstrSELECT & "M_店舗.店舗CD,M_店舗.店舗名称,"
	end if	
	
	apstrSELECT = apstrSELECT & "sum(" & Fnm & ".数量) as 数量" _
				& ",sum(" & Fnm & ".売価金額) as 売価金額" _
				& ",sum(" & Fnm & ".原価金額) as 原価金額" _
				& ",(" & "sum(" & Fnm & ".売価金額)" & "-" & "sum(" & Fnm & ".原価金額)) as 粗利" 

'	if apGKflg = 0 and agintJyoken = "3" and agstrDateF = agstrDateT then
	if agintCyouHyo="1" and agintJyoken = "3" and agstrDateF = agstrDateT then
		'日指定で1日のときは天候と曜日区分を取得
		apstrSELECT = apstrSELECT & ",A_日別売上F.曜日区分,A_日別売上F.天候"
	end if
'	if apGKflg = 2  and agintJyoken = "3" and agstrDateF = agstrDateT then
'		apstrSELECT = apstrSELECT & ",0 as 曜日区分,0 as 天候"
'	end if

'------------------------------------------------------------------------------------------
'FROM句作成
'------------------------------------------------------------------------------------------
'	if apGKflg <> 1 and agintJyoken = "3" and agstrDateF = agstrDateT then
	if agintCyouHyo="1" and agintJyoken = "3" and agstrDateF = agstrDateT then
		'日指定で1日のときは天候と曜日区分を取得
		apstrFROM = " from " & Fnm & ",A_日別売上F"			 
	else
		apstrFROM = " from " & Fnm 			 
	end if
'	if apGKflg <> 1 then	'店舗計以外
	if (agintTenpoTani="1" or agintTenpoTani="2") then
		apstrFROM = apstrFROM & " ,M_店舗,M_" & apstrTaniNm		 
	else
		apstrFROM = apstrFROM & " ,M_店舗"		 
	end if

'------------------------------------------------------------------------------------------
'WHERE句作成
'------------------------------------------------------------------------------------------
	if agintJyoken = "3" then
'		if apGKflg <> 1 and agstrDateF = agstrDateT then
		if agintCyouHyo="1" and agstrDateF = agstrDateT then
			apstrWHERE = " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
				 & "" & Fnm & ".売上日 = '" & agstrDateF & "' " _
				 & "and A_日別売上F.企業CD = " & Fnm & ".企業CD " _
				 & "and A_日別売上F.店舗CD = " & Fnm & ".店舗CD " _
				 & "and A_日別売上F.売上日 = '" & agstrDateF & "' " 
		else
			apstrWHERE = " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上日 >= '" & agstrDateF & "' and " & Fnm & ".売上日 <= '" & agstrDateT & "'"
		end if
'		'開店分のみ抽出
'		apstrWHERE = apstrWHERE & " AND M_店舗.開店日 IS NOT NULL"
'		apstrWHERE = apstrWHERE & " AND M_店舗.開店日 <> ''"
'		apstrWHERE = apstrWHERE & " AND " & Fnm & ".売上日 >= M_店舗.開店日"
'		apstrWHERE = apstrWHERE & " AND " & Fnm & ".売上日 <= M_店舗.閉店日 "
	else
		apstrWHERE = " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "'"
	end if
		
	apstrWHERE = apstrWHERE & " and " & Fnm & ".数量 <> 0 "
	
	if agintTenpoTani = "3" then
		tenpo = 0
		if agstrTenpoData(0) <> "0" then
			n = cint(len(agstrMeisaiTenpo))
			i = 0
			apstrWHERE = apstrWHERE & " and ("
			do until i = n
				i = i + 4
				tenpo = left(agstrMeisaiTenpo,i)
				if i <> 4 then
					apstrWHERE = apstrWHERE & " or "
					tenpo = right(tenpo,4)
				end if
	'			if apGKflg <> 1 and agintJyoken = "3" and agstrDateF = agstrDateT then
				if agintJyoken = "3" and agintCyouHyo="1" and agstrDateF = agstrDateT then
					apstrWHERE = apstrWHERE & " (" & Fnm & ".店舗CD = " & tenpo & " and" _
								& " A_日別売上F.店舗CD = " & tenpo & ")"
				else
					apstrWHERE = apstrWHERE & " " & Fnm & ".店舗CD = " & tenpo  
				end if
			loop
			apstrWHERE = apstrWHERE & ")"
		end if
	end if
	
'	if apGKflg <> 1 then
	if (agintTenpoTani="1" or agintTenpoTani="2") then
		apstrWHERE = apstrWHERE & " and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD" _
				   & " and M_" & apstrTaniNm & ".企業CD = M_店舗.企業CD and M_" & apstrTaniNm & "." & apstrTaniNm & "CD = M_店舗." & apstrTaniNm & "CD"
	else
		apstrWHERE = apstrWHERE & " and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD"	
	end if
	
	if agintTenpoKbn = 1 and (agintTenpoTani="1" or agintTenpoTani="2") then
		if agintCD <> "NOSELECT" then
			apstrWHERE = apstrWHERE & " and M_店舗." & apstrTaniNm & "CD = " & agintCD
		end if
	end if
'------------------------------------------------------------------------------------------
'GROUP BY句		
'------------------------------------------------------------------------------------------
'	select case apGKflg
'	case 0
'		if agintJyoken = "3" and agstrDateF = agstrDateT then
'			apstrGROUPBY = " GROUP BY A_日別売上F.曜日区分,A_日別売上F.天候,"
'		else
'			apstrGROUPBY = " GROUP BY "
'		end if			
'		apstrGROUPBY = apstrGROUPBY & "M_" & apstrTaniNm & "." & apstrTaniNm & "CD,M_" & apstrTaniNm & "." & apstrTaniNm & "名称" 
'		apstrGROUPBY = apstrGROUPBY & ",M_店舗.店舗CD,M_店舗.店舗名称" 
'	case 1
'		apstrGROUPBY = "" 
'	case 2
'		apstrGROUPBY = " GROUP BY M_" & apstrTaniNm & "." & apstrTaniNm & "CD,M_" & apstrTaniNm & "." & apstrTaniNm & "名称" 
'	end select	

	if agintCyouHyo="1" and agintJyoken = "3" and agstrDateF = agstrDateT then
		apstrGROUPBY = " GROUP BY A_日別売上F.曜日区分,A_日別売上F.天候"
	else
		apstrGROUPBY = ""
	end if			
	if (agintTenpoTani="1" or agintTenpoTani="2") then
		if apstrGROUPBY = "" then
			apstrGROUPBY = apstrGROUPBY & " GROUP BY M_" & apstrTaniNm & "." & apstrTaniNm & "CD,M_" & apstrTaniNm & "." & apstrTaniNm & "名称" 
		else
			apstrGROUPBY = apstrGROUPBY & " ,M_" & apstrTaniNm & "." & apstrTaniNm & "CD,M_" & apstrTaniNm & "." & apstrTaniNm & "名称" 
		end if
	end if
	if (agintTenpoTani="1" or agintTenpoTani="2" or agintTenpoTani="3") and agintCyouHyo="1" then
		if apstrGROUPBY = "" then
			apstrGROUPBY = apstrGROUPBY & " GROUP BY M_店舗.店舗CD,M_店舗.店舗名称" 
		else
			apstrGROUPBY = apstrGROUPBY & " ,M_店舗.店舗CD,M_店舗.店舗名称" 
		end if
	end if


'------------------------------------------------------------------------------------------
'SQL作成
'------------------------------------------------------------------------------------------
	'SELECT
'	select case apGKflg
'	case 0	'明細
'		apstrSql = "SELECT A." & apstrTaniNm & "CD as 地区業態CD,A." & apstrTaniNm & "名称 as 地区業態名称,A.店舗CD,A.店舗名称,"
'	case 1	'総合計
'		apstrSql = "SELECT '99999' as 地区業態CD,'99999' as 地区業態名称,'99999' as 店舗CD,'99999' as 店舗名称,'6' as 天候,"
'	case 2	'地区または業態合計
'		apstrSql = "SELECT A." & apstrTaniNm & "CD as 地区業態CD,A." & apstrTaniNm & "名称 as 地区業態名称,9999 as 店舗CD,'' as 店舗名称,'6' as 天候,"
'	end select

	select case agintTenpoTani
	case "1","2"
		apstrSql = "SELECT A." & apstrTaniNm & "CD as 地区業態CD,A." & apstrTaniNm & "名称 as 地区業態名称,"
	case "3","4"
		apstrSql = "SELECT '9999' as 地区業態CD,'9999' as 地区業態名称,"
	end select

	if agintCyouHyo="1" then
		apstrSql = apstrSql & "A.店舗CD,A.店舗名称,"
	else
		apstrSql = apstrSql & "'9999' as 店舗CD,'9999' as 店舗名称,"
	end if

	if agintPrevTani = "2" then	'部門別の場合
		apstrSql = apstrSql & "A.ﾒﾆｭｰ部門CD,A.ﾒﾆｭｰ部門名称," _
							& "rtrim(CONVERT(varchar,A.ﾒﾆｭｰ部門CD)+A.ﾒﾆｭｰ部門名称) as 部門別Key,"
	end if
	apstrSql = apstrSql & "A.ﾒﾆｭｰCD,A.ﾒﾆｭｰ名称" _
			 & ",A.数量,A.売価金額,A.原価金額,A.粗利" 

'	if (apGKflg = 0) and agintJyoken = "3" and agstrDateF = agstrDateT then
	if agintCyouHyo="1" and agintJyoken = "3" and agstrDateF = agstrDateT then
		apstrSql = apstrSql & ",A.曜日区分,A.天候" 
	else
		apstrSql = apstrSql & ",0 as 曜日区分,'6' as 天候" 
	end if	
	
	apstrSql = apstrSql & "," _
			 & "CASE" _
			 & " WHEN B." & apstrKomoku & " = 0 THEN 0 " _
	         & " ELSE A." & apstrKomoku & "/B." & apstrKomoku & "*100 " _
	         & "END as 構成比 " _
			 & "FROM (" _
			 & apstrSELECT 
	if agintPrevTani = "2" then	'部門別の場合
		apstrSql = apstrSql & "," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰ部門名称 " 
	end if

	apstrSql = apstrSql & "," & Fnm & ".ﾒﾆｭｰCD," & Fnm & ".ﾒﾆｭｰ名称" _
			 & apstrFROM & apstrWHERE & apstrGROUPBY 
	if apstrGROUPBY = "" then
		apstrSql = apstrSql & " GROUP BY "
	else		 
		apstrSql = apstrSql & ","
	end if	 
	apstrSql = apstrSql & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰ部門名称," _	
			 & Fnm & ".ﾒﾆｭｰCD," & Fnm & ".ﾒﾆｭｰ名称) as A,(" _	
			 & apstrSELECT 

	if agintPrevTani = "2" then	'部門別の場合
		apstrSql = apstrSql & "," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰ部門名称 " 
	end if
	apstrSql = apstrSql & apstrFROM & apstrWHERE & apstrGROUPBY 
			 
	if agintPrevTani = "2" then	'部門別の場合
		if apstrGROUPBY = "" then
			apstrSql = apstrSql & " GROUP BY " & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰ部門名称 " 
		else		 
			apstrSql = apstrSql & "," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰ部門名称 " 
		end if	 
	end if
			 
	apstrSql = apstrSql & ") as B " 

'	if apGKflg = 0 then
'		apstrSql = apstrSql & "WHERE A.店舗CD=B.店舗CD " 
'	else
'		if apGKflg = 2 then
'			apstrSql = apstrSql & "WHERE A." & apstrTaniNm & "CD=B." & apstrTaniNm & "CD " 
'		end if
'	end if
	
	apstrWhere2=""
	if (agintTenpoTani = "1" or agintTenpoTani = "2") then
		apstrWhere2 = "WHERE A." & apstrTaniNm & "CD=B." & apstrTaniNm & "CD " 
	end if
	if agintCyouHyo="1" then	
		if apstrWhere2 = "" then
			apstrWhere2 = apstrWhere2 & " WHERE A.店舗CD=B.店舗CD"
		else
			apstrWhere2 = apstrWhere2 & " AND A.店舗CD=B.店舗CD"
		end if
	end if	

	if agintPrevTani = "2" then	'部門別の場合
		if apstrWhere2 = "" then
			apstrWhere2 = apstrWhere2 & " Where "
		else
			apstrWhere2 = apstrWhere2 & " And "
		end if
		apstrWhere2 = apstrWhere2 & "A.ﾒﾆｭｰ部門CD=B.ﾒﾆｭｰ部門CD " _
							& "and A.ﾒﾆｭｰ部門名称=B.ﾒﾆｭｰ部門名称 "
	end if
	
	apstrSql = apstrSql & apstrWhere2

	'ORDER BY句
	'if apGKflg = 0 AND (agstrTenpoData(0) = "0" OR ubound(agstrTenpoData) > 0) then
'		afMakeSql = apstrSql
'		exit function'
'	end if
		
'	select case apGKflg
'	case 0
'		apstrSql = apstrSql & " order by A." & apstrTaniNm & "CD asc,A.店舗CD asc, " 
'	case 1
'		apstrSql = apstrSql & " order by "			
'	case 2
'		apstrSql = apstrSql & " order by A." & apstrTaniNm & "CD asc,A.店舗CD asc, " 
'	end select

	if agintCyouHyo="1" then
		if (agintTenpoTani = "1" or agintTenpoTani = "2") then
			apstrSql = apstrSql & " order by A." & apstrTaniNm & "CD asc,"
		else
			apstrSql = apstrSql & " order by "
		end if			
		apstrSql = apstrSql & "A.店舗CD asc," 
	else
		if (agintTenpoTani = "1" or agintTenpoTani = "2") then
			apstrSql = apstrSql & " order by A." & apstrTaniNm & "CD asc," 
		else
			apstrSql = apstrSql & " order by "
		end if
	end if

	if agintPrevTani = "2" then	'部門別の場合
		apstrSql = apstrSql & "A.ﾒﾆｭｰ部門CD asc,A.ﾒﾆｭｰ部門名称 asc," 
	end if

	select case agintsort 
	case 1	'金額順
		apstrSql = apstrSql & "A.売価金額 desc,A.数量 desc,A.粗利 desc,A.ﾒﾆｭｰCD asc" 
	case 2	'数量順
		apstrSql = apstrSql & "A.数量 desc,A.売価金額 desc,A.粗利 desc,A.ﾒﾆｭｰCD asc" 
	case 3	'粗利順
		apstrSql = apstrSql & "A.粗利 desc,A.数量 desc,A.売価金額 desc,A.ﾒﾆｭｰCD asc" 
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
