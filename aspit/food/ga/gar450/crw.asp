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


<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: レポートのプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/05/24 Ver 001 版数を001とする  by 山村
'*  更新履歴	  : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
%>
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
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apstrNow					'ﾌﾟﾚﾋﾞｭｰ押下時間
Dim apFcOwnerKigyoCd			'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apintJyoken					'引継検索条件【1:年度 2:月度 3:日】
Dim apstrSelKigyoCd				'選択企業CD
Dim aplngSelKigyoCd				'検索対象企業CD
Dim apstrSelKigyoNm				'検索対象企業名称
Dim aplngGyotaiCd				'業態CD
Dim apstrTenpoData				'選択店舗データ
Dim apintYearF					'対象年FROM
Dim apintMonthF					'対象月FROM
Dim apintDateF					'対象日FROM
Dim apintYearT					'対象年TO
Dim apintMonthT					'対象月TO
Dim apintDateT					'対象日TO

Dim apGokeiFlg					'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
Dim apRuikeiFlg					'累計表示ﾌﾗｸﾞ(年度、月度をまたぐ場合は非表示 0:表示,0以外:非表示)

Dim apstrDateF					'明細対象期間FROM
Dim apstrDateT					'明細対象期間TO
Dim apstrRuikeiDateF			'累計対象期間FROM
Dim apstrRuikeiDateT			'累計対象期間TO
Dim apstrDateF_F				'明細対象期間FROM(日付)
Dim apstrDateF_T				'明細対象期間FROM_To(日付)
Dim apstrDateT_F				'明細対象期間TO_From(日付)
Dim apstrDateT_T				'明細対象期間TO(日付)
	
Dim apstrHeader					'対象期間ヘッダ
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apstrEigyoF					'営業開始時間
Dim apstrEigyoT					'営業終了時間
Dim apstrBunseki				'分析時間単位
Dim apstrOutPut					'出力時間区分
Dim apstrOutSort(47,0)			'時間表示順位
Dim apWkJikanTai()				'時間帯マスタ(比較用)
	
Dim apstrSql					'SQL文
Dim apDataFlg	
	
	'メイン
	call asMain

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
Dim xSql				'SQL
Dim xResult				'検索結果
Dim xCnt				'検索結果件数
Dim xTaisyoKigyo()		'対象企業(FCｻﾞｰ)
Dim xIdx				'ｲﾝﾃﾞｯｸｽ
Dim xCol				'ｲﾝﾃﾞｯｸｽ
Dim xStatus				'ｽﾃｰﾀｽ表示回数(ｶｳﾝﾄﾀﾞｳﾝ)
Dim xWkMax				'MAX値

'WK(比較用)
Dim xWK_KigyoCd			'WK企業CD
Dim xBunseki
Dim xOutPut
Dim xOutSort(47,0)

On Error Resume Next
	
	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	apstrNow=Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")	

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrNow)
	end if
	if Request("hidFcKbn")<>"0" then
		'引継企業CD
		apFcOwnerKigyoCd = Session("wk_ComCD")
	end if
	'引継検索条件【1:年度 2:月度 3:日】
	apintJyoken = cint(Request("rdoJyoken"))
	'引継選択企業CD
	apstrSelKigyoCd = Request("selKigyoList")
	'引継選択店舗CD
	apstrTenpoData = Request("selTenpoList")
	'FROM
	apintYearF = Request("TaisyoFrom_Year")		'年
	apintMonthF = Request("TaisyoFrom_Month")	'月
	apintDateF = Request("TaisyoFrom_Day")		'日
	'TO 
	apintYearT = Request("TaisyoTo_Year")		'年
	apintMonthT = Request("TaisyoTo_Month")		'月
	apintDateT = Request("TaisyoTo_Day")		'日

	'変数初期化
	apDataFlg = false	
	apstrDateF_F = ""
	apstrDateT_T = ""
	apGokeiFlg = "1"
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'表示対象企業取得(業態単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,M_店舗.業態CD"
	for xIdx=0 to 47
		xSql = xSql & ",IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ")"
	next
	xSql = xSql & ",IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位),IsNull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分)"

	xSql = xSql & " FROM M_企業"
    xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
	if apFcOwnerKigyoCd<>"" then
		xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	end if
	if left(apstrTenpoData,8)<>"NOSELECT" then

'2009/06/15:UPD-start by katahira
'		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	'FC以外の場合(gar020)
	if Request("hidFcKbn")="0" then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		
	'FCジーの場合(gar450)
	else
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	
	end if
		
'2009/06/15:UPD-end by katahira		
	end if
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
	xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_売上業態基本"
	xSql = xSql & "   ON M_店舗.企業CD=M_売上業態基本.企業CD"
	xSql = xSql & "  AND M_店舗.業態CD=M_売上業態基本.業態CD"
	xSql = xSql & " INNER JOIN M_売上基本"
	xSql = xSql & "   ON M_店舗.企業CD=M_売上基本.企業CD"
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD"

	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		call cfCloseDatabase
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "asMain(crw.asp):" & "【SQL】" & xSql, "Error", "gar450")
		call asErrorHTML(99)
		call cfCloseDatabase
		exit sub
	end select	

	xWK_KigyoCd = 0
		
	'対象企業分ループ
	for xIdx=0 to xCnt-1	

		'◆ メイン処理 ◆
		apstrKessanD=xTaisyoKigyo(1,xIdx)
		apstrKessanM=xTaisyoKigyo(2,xIdx)
		apintGetudoFlg=xTaisyoKigyo(3,xIdx)
		apintNendoFlg=xTaisyoKigyo(4,xIdx)
		aplngSelKigyoCd=xTaisyoKigyo(0,xIdx)
		apstrSelKigyoNm=xTaisyoKigyo(5,xIdx)
		aplngGyotaiCd=xTaisyoKigyo(6,xIdx)
		xBunseki=apstrBunseki
		apstrBunseki=xTaisyoKigyo(55,xIdx)
		xOutPut=apstrOutPut
		apstrOutPut=xTaisyoKigyo(56,xIdx)
		
		for xCol=7 to 54
			xOutSort(xCol-7,0)=apstrOutSort(xCol-7,0)
			apstrOutSort(xCol-7,0)=xTaisyoKigyo(xCol,xIdx)
		next
		
		if clng(xWK_KigyoCd) <> clng(aplngSelKigyoCd) then
			'対象日付・累積日付を取得
			if Not(afGetHiduke()) then exit sub
		end if
		
		'合計表示判断
		if cint(apGokeiFlg)=1 and cint(xIdx)<>0 then
			if cint(xBunseki)<>cint(apstrBunseki) then apGokeiFlg=0
			if cint(xOutPut)<>cint(apstrOutPut) then apGokeiFlg=0
			for xCol=0 to 47
				if cint(apstrOutSort(xCol,0))<>cint(xOutSort(xCol,0)) then
					apGokeiFlg=0
					exit for
				end if
			next
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'SQL文作成
		if Not(asWkCreate(apstrNow)) then
			call asErrorHTML(99)
			call cfCloseDatabase
			exit sub
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		xWK_KigyoCd = aplngSelKigyoCd
	next
	
	if cstr(apGokeiFlg)="1" and left(apstrTenpoData,8)="NOSELECT" then
		if Not(afTotalSQL) then
			call asErrorHTML(99)
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			exit sub
		end if		
	end if

	if Not(apDataFlg) then
		call asErrorHTML(0)
		call cfCloseDatabase
		exit sub
	end if
	
	'レポート表示
	if afOpenRpt() = false then exit sub
	
end sub
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRepSQL

On Error Resume Next
	
	xRepSQL = " SELECT 企業CD,企業名称,店舗CD,店舗名称,天候,SESSIONID,作成日時,FCKEY,対象期間F,対象期間T"
	xRepSQL = xRepSQL & " FROM WA_FC時間別売上" 
	xRepSQL = xRepSQL & " WHERE 作成日時 = '" & apstrNow & "'"
	xRepSQL = xRepSQL & " AND SESSIONID = '" & SESSION.SessionID & "'"
	xRepSQL = xRepSQL & " GROUP BY 企業CD,企業名称,店舗CD,店舗名称,SESSIONID,作成日時,FCKEY,天候,対象期間F,対象期間T"
	xRepSQL = xRepSQL & " ORDER BY FCKEY"
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
		
		Set rptServer = CreateObject (AR_GAR450 & ".ReportServer")
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
		iWhichRpt = CInt(Request.QueryString("cboReport"))

		rptServer.Report = CInt(RPT_GAR020)

		rptServer.EnhancedLogging = False
		rptServer.RptPath = RPT_OUTPUT_PATH
		
		rptServer.SQL = xRepSQL
		
		'ﾊﾟﾗﾒｰﾀ指定(売上日報 GAR010と変数共有)
		rptServer.PagePtn             = Request("hidPage")
		rptServer.DatePtn             = Request("hidDate")
		rptServer.timePtn             = Request("hidTime")
		rptServer.gar010_KigyoCD      = apFcOwnerKigyoCd		'企業CD
		rptServer.gar010_KigyoNM      = Session("wk_ComName")	'企業名称
		rptServer.gar010_Taisyobi     = apstrHeader				'対象期間ヘッダ
		rptServer.gar010_Jyoken       = apintJyoken				'検索条件
		rptServer.gar010_UriageF      = apstrDateF				'対象日付FROM
		rptServer.gar010_UriageT      = apstrDateT				'対象日付TO

		'レポートを作成します。
		bRunSuccess = rptServer.RunReport()

		fName = rptServer.FileName

		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
		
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
			Call SendActiveXHTML(False,"parent.fraCommand.afPreview();")
			
		Else '<!-- rptServer.RunReport() 失敗 -->
			
			Call SendRunReportError()
		End If
			
		Set rptServer = Nothing

		Call CloseAndCleanup()

	'★★★★ここまで★★★★★
	
	
	'◆ 戻り値セット ◆
	afOpenRpt = true
	
end function
%>


<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xKessanM				'決算月
Dim apstrChkFrom			'月度（年度）チェック用日付FROM
Dim apstrChkTo				'月度（年度）チェック用日付TO
Dim xDateF_F				'明細対象期間FROM(日付)
Dim xDateF_T				'明細対象期間FROM_To(日付)
Dim xDateT_F				'明細対象期間TO_From(日付)
Dim xDateT_T				'明細対象期間TO(日付)

	afGetHiduke = false		'戻り値初期化
	
	'◇ 対象期間を設定する ◇
	select case apintJyoken
	case 1
	'----- 年度指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF
		call csChangeNendo(apstrDateF,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		apstrDateT = apintYearT
		call csChangeNendo(apstrDateT,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg),xDateT_F,xDateT_T)
		
		'対象期間ヘッダ
		apstrHeader = Left(apstrDateF,4) & "年度" & _
					  " ～ " & Left(apstrDateT,4) & "年度" 
		'累計表示無し
		apRuikeiFlg = 1
	case 2
	'----- 月度指定 ------
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF
		call csGetGetudoDate(apstrDateF,cint(apstrKessanD),cint(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		apstrDateT = apintYearT & "/" & apintMonthT
		call csGetGetudoDate(apstrDateT,cint(apstrKessanD),cint(apintGetudoFlg),xDateT_F,xDateT_T)
		xKessanM = cint(apstrKessanM) + 1
		if (xKessanM = 13) then
			xKessanM  = "01"
		else
			xKessanM = right("00" & xKessanM,2)
		end if
		
		'年度チェック
		if (cfGetNendo(apstrDateF,cint(apstrKessanM),cint(apintNendoFlg)) = cfGetNendo(apstrDateT,cint(apstrKessanM),cint(apintNendoFlg))) then
			'＜累計表示有り＞
			apRuikeiFlg = "0"
		else
			'＜累計表示無し＞
			apRuikeiFlg = "1"
		end if

		'③累計対象日FROM
		if (xKessanM <= apintMonthF) or (xKessanM = "12") then
			apstrRuikeiDateF = apintYearF & "/" & xKessanM
		else
			apstrRuikeiDateF = apintYearF - 1 & "/" & xKessanM
		end if

		'④累計対象日TO
		apstrRuikeiDateT = apintYearT & "/" & apintMonthT
		
		'対象期間ヘッダ
		apstrHeader = Left(apstrDateF,4) & "年" & _
					  Mid(apstrDateF,6,2) & "月度" & _
					  " ～ " 			  
		apstrHeader = apstrHeader & _
				      Left(apstrDateT,4) & "年" & _
				      Mid(apstrDateT,6,2) & "月度"	
	case 3
	'----- 日指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'②明細対象期間TO
		apstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		apstrChkFrom = cfChangeNengetudo(apstrDateF,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		apstrChkTo = cfChangeNengetudo(apstrDateT,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		
		if (apstrChkFrom = apstrChkTo) then
			'＜累計表示あり＞
			apRuikeiFlg = "0"
		else
			'＜累計表示なし＞
			apRuikeiFlg = "1"
		end if
		'③累計対象日FROM
		if (cint(apstrKessanD) = 99) then
			apstrRuikeiDateF = left(apstrDateF,8) & "01"
		else
			if (right(apstrDateF,2) > right("00" & apstrKessanD,2)) then
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & apstrKessanD,2)
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & datepart("d",dateadd("d",1,apstrRuikeiDateF)),2)
			else
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & apstrKessanD,2)
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & datepart("d",dateadd("d",1,apstrRuikeiDateF)),2)
				apstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,apstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,apstrRuikeiDateF)),2) & "/" & right(apstrRuikeiDateF,2)
			end if
		end if
		'④累計対象日TO
		apstrRuikeiDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT
	
		'対象期間ヘッダ
		'FROM～TOが同じ日は、曜日も表示する
		if apstrDateF = apstrDateT then
			apstrHeader = Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(apstrDateF)
		else
			apstrHeader = Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(apstrDateT,4) & "年" & _
						  Mid(apstrDateT,6,2) & "月" & _
						  Right(apstrDateT,2) & "日"
		end if
	end select
	
	if xDateF_F <> apstrDateF_F and apstrDateF_F <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	if xDateT_T <> apstrDateT_T and apstrDateT_T <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	
	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	apstrDateT_F = xDateT_F
	apstrDateT_T = xDateT_T
	
	afGetHiduke = true		'戻り値初期化

end function
%>

<%
function afTotalSQL()
'************************************************************************
'*  関数名　　: afTotalSQL() 
'*  版数　　　: 001
'*  機能概要　: 総合計計算
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

On Error Resume Next
	
	afTotalSQL = false

	'時間別の総合計
	xSql = " INSERT INTO WA_FC時間別売上 ("
	xSql = xSql & " SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,天候,店舗名称"
	xSql = xSql & ",時間出力順,時間帯出力順,時間名称,時間帯名称,累計表示区分,対象期間F,対象期間T"
	xSql = xSql & ",客数,売上,累計客数,累計売上)"
	xSql = xSql & " SELECT SESSIONID,作成日時,'99999999999999',99999999,'',99999,0,''"
	xSql = xSql & ",時間出力順,時間帯出力順,時間名称,時間帯名称,累計表示区分,対象期間F,対象期間T"
	xSql = xSql & ",SUM(客数),SUM(売上),SUM(累計客数),SUM(累計売上)"
	xSql = xSql & " FROM WA_FC時間別売上"
	xSql = xSql & " WHERE SESSIONID='" & SESSION.SESSIONID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrNow & "'"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,時間出力順,時間帯出力順,時間名称,時間帯名称,累計表示区分,対象期間F,対象期間T"
	objconn.execute xSql
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & "【SQL】" & xSql, "Error", "gar450")
		exit function
	end if

	'ﾒﾆｭｰ部門別の総合計
	xSql = " INSERT INTO WA_FCﾒﾆｭｰ部門売上 ("
	xSql = xSql & " SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,天候,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,累計表示区分,対象期間F,対象期間T"
	xSql = xSql & ",金額,合計金額)"
	xSql = xSql & " SELECT SESSIONID,作成日時,'99999999999999',99999999,'',99999,0,''"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,累計表示区分,対象期間F,対象期間T"
	xSql = xSql & ",SUM(金額),SUM(合計金額)"
	xSql = xSql & " FROM WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID='" & SESSION.SESSIONID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrNow & "'"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,累計表示区分,対象期間F,対象期間T"
	objconn.execute xSql
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & "【SQL】" & xSql, "Error", "gar450")
		exit function
	end if
	
	afTotalSQL = True

end function
%>


<%
function asWkCreate(pNow)
'************************************************************************
'*  関数名　　: Sub asWkCreate(pNow) 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
	
'◆ 変数宣言 ◆
Dim xCnt
Dim xSql
Dim xResult
Dim xJikanData()
Dim xJikantaiTbl()
Dim xDataCnt
Dim xIdx 
Dim xTimeIdx
Dim xRow

Dim xTenko			'天候
Dim	xOutSort		'時間出力順
Dim xOutSort2		'時間帯出力順
Dim xJikanNm		'時間名称
Dim xJikantaiNm		'時間帯名称
Dim xKyakuSu		'客数
Dim xKyakuSuR		'客数累計
Dim xUriageKin		'売上金額
Dim xUriagekinR		'売上金額累計

Dim xJikanTblNm		'時間別売上ﾃｰﾌﾞﾙ名
Dim xMenuTblNm		'ﾒﾆｭｰ別売上ﾃｰﾌﾞﾙ名
Dim xFieldNm		'検索日付ﾌｨｰﾙﾄﾞ
Dim xTenpoMSQL		'絞込み店舗マスタSQL
Dim xUriDateF		'対象日付FROM
Dim xUriDateT		'対象日付TO
Dim xUriRuiDateF	'累計日付FROM
Dim xUriRuiDateT	'累計日付TO

	asWkCreate = false

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	select case cint(apintJyoken)
	case 1,2	
	'年,月指定の場合
		xJikanTblNm = "A_月別時間売上F"
		xMenuTblNm = "A_月別ﾒﾆｭｰF"
		if cint(apintJyoken)=1 then
			xFieldNm		= "売上年度"
			xUriRuiDateF	= apstrDateF
			xUriRuiDateT	= apstrDateT
		else
			xFieldNm		= "売上年月"
			xUriRuiDateF	= apstrRuikeiDateF
			xUriRuiDateT	= apstrRuikeiDateT
        end if
	case 3
	'日指定の場合
		xJikanTblNm  = "A_日別時間売上F"
		xMenuTblNm = "A_日別ﾒﾆｭｰF"
		xFieldNm     = "売上日"
        xUriRuiDateF = apstrRuikeiDateF
        xUriRuiDateT = apstrRuikeiDateT
	end select
	
	'共通項目
    xUriDateF = apstrDateF
    xUriDateT = apstrDateT        
	
	'店舗絞込み(ｻﾌﾞｸｴﾘ)
    xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 店舗区分=0"
	if apFcOwnerKigyoCd<>"" then
		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	end if
	if left(apstrTenpoData,8)<>"NOSELECT" then

'2009/06/15:UPD-start by katahira
'		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		'FC以外の場合(gar020)
		if Request("hidFcKbn")="0" then
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
			
		'FCジーの場合(gar450)
		else
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	
		end if
		
'2009/06/15:UPD-end by katahira	
	end if
	xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & aplngSelKigyoCd 
	xTenpoMSQL = xTenpoMSQL & " AND 業態CD=" & aplngGyotaiCd & ") M_店舗 "

'時間別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

    '◆ SQL文作成 ◆
	xSql =        " SELECT TBL_時間.企業CD,'" & apstrSelKigyoNm & "'" 
	xSql = xSql & ",TBL_時間.店舗CD,TBL_時間.店舗名称"
	
	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
    if (apintJyoken = 3) and (apstrDateF = apstrDateT) then
		xSql = xSql & ",TBL_天候.天候"
 	else
		xSql = xSql & ",0 AS 天候"
	end if
    
	'日計を抽出
	xSql = xSql & ",TBL_時間.時間,TBL_時間.分"
	if cint(apstrOutPut)=1 then
		xSql = xSql & ",TBL_時間.O客数,TBL_時間.O金額,TBL_時間.O累計客数,TBL_時間.O累計金額"
	else
		xSql = xSql & ",TBL_時間.S客数,TBL_時間.S金額,TBL_時間.S累計客数,TBL_時間.S累計金額"
	end if
	xSql = xSql & " FROM (SELECT 企業CD,業態CD,店舗CD,店舗名称,時間,分"
	xSql = xSql & "              ,SUM(O客数) O客数,SUM(O金額) O金額,SUM(S客数) S客数,SUM(S金額) S金額"
	xSql = xSql & "              ,SUM(O累計客数) O累計客数,SUM(O累計金額) O累計金額,SUM(S累計客数) S累計客数,SUM(S累計金額) S累計金額,SUM(ﾌﾗｸﾞ) ﾌﾗｸﾞ"
	xSql = xSql & "       FROM (SELECT " & xJikanTblNm & ".企業CD,業態CD," & xJikanTblNm & ".店舗CD,店舗名称"
	if cint(apstrBunseki)=0 then			
		xSql = xSql & ",時間,'00' 分"
	else
		xSql = xSql & ",時間,CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	end if
	xSql = xSql & "              ,O客数,O金額,S客数,S金額,0 O累計客数,0 O累計金額,0 S累計客数,0 S累計金額,1 ﾌﾗｸﾞ"
	xSql = xSql & "        FROM " & xJikanTblNm & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & "          ON " & xJikanTblNm & ".企業CD=M_店舗.企業CD"
	xSql = xSql & "         AND " & xJikanTblNm & ".店舗CD=M_店舗.店舗CD"
	xSql = xSql & "        WHERE " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	if cint(apRuikeiFlg)=0 then	'累計表示有り
		xSql = xSql & "     UNION ALL SELECT " & xJikanTblNm & ".企業CD,業態CD," & xJikanTblNm & ".店舗CD,店舗名称"
		if cint(apstrBunseki)=0 then			
			xSql = xSql & ",時間,'00' 分"
		else
			xSql = xSql & ",時間,CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
		end if
		xSql = xSql & "              ,0 as O客数, 0 as O金額, 0 as S客数, 0 as S金額 "
		xSql = xSql & "              ,SUM(O客数) O累計客数,SUM(O金額) O累計金額,SUM(S客数) S累計客数,SUM(S金額) S累計金額,1 ﾌﾗｸﾞ"
''		xSql = xSql & "              ,0,0,0,0,SUM(O客数) O累計客数,SUM(O金額) O累計金額,SUM(S客数) S累計客数,SUM(S金額) S累計金額,1 ﾌﾗｸﾞ"
		xSql = xSql & "        FROM " & xJikanTblNm & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & "          ON " & xJikanTblNm & ".企業CD=M_店舗.企業CD"
		xSql = xSql & "         AND " & xJikanTblNm & ".店舗CD=M_店舗.店舗CD"
		xSql = xSql & "        WHERE " & xFieldNm & " BETWEEN '" & xUriRuiDateF & "' AND '" & xUriRuiDateT & "'"
		xSql = xSql & "        GROUP BY " & xJikanTblNm & ".企業CD,業態CD," & xJikanTblNm & ".店舗CD,店舗名称,時間,分"
	end if
	xSql = xSql & "      ) WKTBL"
	xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD,店舗名称,時間,分) TBL_時間"		
    if (apintJyoken = 3) and (apstrDateF = apstrDateT) then
		xSql = xSql & " LEFT JOIN (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,A_日別売上F.天候"
		xSql = xSql & "            FROM A_日別売上F INNER JOIN " & xTenpoMSQL
		xSql = xSql & "              ON A_日別売上F.企業CD=M_店舗.企業CD"
		xSql = xSql & "             AND A_日別売上F.店舗CD=M_店舗.店舗CD"
		xSql = xSql & "            WHERE 売上日 BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "') TBL_天候"
		xSql = xSql & "   ON TBL_時間.企業CD=TBL_天候.企業CD"
		xSql = xSql & "  AND TBL_時間.店舗CD=TBL_天候.店舗CD"
	end if
	xSql = xSql & " WHERE ﾌﾗｸﾞ>0" 
	xSql = xSql & " ORDER BY TBL_時間.企業CD,TBL_時間.店舗CD"
	xResult = cfMkArraySearchData(xSql,xDataCnt,xJikanData,false)		
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		asWkCreate=true
		exit function
	end select	
	
	'業態別時間帯取得
	xSql = " SELECT 出力順,開始時間,開始分,終了時間,終了分,時間帯名称 "
	xSql = xSql & " FROM M_売上業態基本 LEFT JOIN M_時間帯業態"
	xSql = xSql & " ON M_売上業態基本.企業CD=M_時間帯業態.企業CD"
	xSql = xSql & " AND M_売上業態基本.業態CD=M_時間帯業態.業態CD"
	xSql = xSql & " WHERE M_売上業態基本.企業CD=" & aplngSelKigyoCd
	xSql = xSql & "   AND M_売上業態基本.業態CD=" & aplngGyotaiCd
	xSql = xSql & " ORDER BY 出力順"
	
	xResult = cfMkArraySearchData(xSql,xDataCnt,xJikantaiTbl,false)		
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		'企業別時間帯取得
		xSql = " SELECT 出力順,開始時間,開始分,終了時間,終了分,時間帯名称 "
		xSql = xSql & " FROM M_時間帯 WHERE 企業CD=" & aplngSelKigyoCd
		xSql = xSql & " ORDER BY 出力順"
		xResult = cfMkArraySearchData(xSql,xDataCnt,xJikantaiTbl,false)		
		select case xResult
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(99)
			exit function
		end select	
	case SQL_SUCCESS
		if isNull(xJikantaiTbl(0,0)) then
			erase xJikantaiTbl
			xDataCnt=0
		end if
	end select

	if xDataCnt>0 then
		'時間帯マスタ相違ﾁｪｯｸ
		xIdx=cfArrayCount(apWkJikanTai,2)
		if cint(apGokeiFlg)=1 and xIdx>0 then
			for xIdx=0 to 5
				if cstr(apWkJikanTai(xIdx,xRow))<>cstr(xJikantaiTbl(xIdx,xRow)) then
					apGokeiFlg="0"
					exit for
				end if
			next
		end if
		erase apWkJikanTai
	
		if cint(apGokeiFlg)=1 then
			redim preserve apWkJikanTai(5,ubound(xJikantaiTbl,2))
			for xRow=0 to ubound(xJikantaiTbl,2)
				for xIdx=0 to 5
					apWkJikanTai(xIdx,xRow)=xJikantaiTbl(xIdx,xRow)
				next
			next
		end if
	else
		erase apWkJikanTai
		apGokeiFlg="0"
	end if
		
	objConn.BeginTrans
	
	for xRow=0 to ubound(xJikanData,2)
		xTenko=xJikanData(4,xRow)
		if isNull(xTenko) or xTenko="" then xTenko=0
		xKyakuSu=xJikanData(7,xRow)
		xKyakuSuR=xJikanData(9,xRow)
		xUriageKin=xJikanData(8,xRow)
		xUriagekinR=xJikanData(10,xRow)
		xOutSort=apstrOutSort(cint(xJikanData(5,xRow))*2+Int(cint(xJikanData(6,xRow))/30),0)
		xJikanNm=xJikanData(5,xRow) & "時" & RIGHT("00" & xJikanData(6,xRow),2) & "分台"
		xJikantaiNm=""
		if cint(xOutSort)<>0 then
			xOutSort2=0
			for xIdx=0 to xDataCnt-1
				if RIGHT("00" & xJikantaiTbl(1,xIdx),2)>RIGHT("00" & xJikantaiTbl(3,xIdx),2) then
					if (RIGHT("00" & xJikantaiTbl(1,xIdx),2) & RIGHT("00" & xJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) _
					 Or (RIGHT("00" & xJikantaiTbl(3,xIdx),2) & RIGHT("00" & xJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) then
	'					xJikantaiNm=xJikantaiTbl(5,xIdx)
						xJikantaiNm=xJikantaiTbl(1,xIdx) & ":" & RIGHT("00" & xJikantaiTbl(2,xIdx),2) & "～" & xJikantaiTbl(3,xIdx) & ":" & RIGHT("00" & xJikantaiTbl(4,xIdx),2)
						xOutSort2=xJikantaiTbl(0,xIdx)
					end if
				else
					if (RIGHT("00" & xJikantaiTbl(1,xIdx),2) & RIGHT("00" & xJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) _
					 And (RIGHT("00" & xJikantaiTbl(3,xIdx),2) & RIGHT("00" & xJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) then
	'					xJikantaiNm=xJikantaiTbl(5,xIdx)
						xJikantaiNm=xJikantaiTbl(1,xIdx) & ":" & RIGHT("00" & xJikantaiTbl(2,xIdx),2) & "～" & xJikantaiTbl(3,xIdx) & ":" & RIGHT("00" & xJikantaiTbl(4,xIdx),2)
						xOutSort2=xJikantaiTbl(0,xIdx)
					end if
				end if
			next
			
			'WKに挿入	
			xSql = " INSERT INTO WA_FC時間別売上 ("
			xSql = xSql & " SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,店舗名称,天候"
			xSql = xSql & ",時間出力順,時間名称,時間帯出力順,時間帯名称"
			xSql = xSql & ",客数,売上,累計客数,累計売上,累計表示区分,対象期間F,対象期間T) VALUES "
			xSql = xSql & "('" & SESSION.SESSIONID & "','" & pNow & "'" 
			xSql = xSql & ",'" & RIGHT("000000000" & aplngSelKigyoCd,9) & RIGHT("00000" & xJikanData(2,xRow),5) & "'"
			xSql = xSql & "," & aplngSelKigyoCd & ",'" & apstrSelKigyoNm & "'"
			xSql = xSql & "," & xJikanData(2,xRow) & ",'" & xJikanData(3,xRow) & "'"
			xSql = xSql & "," & xTenko & "," & xOutSort & ",'" & xJikanNm & "'"
			xSql = xSql & "," & xOutSort2 & ",'" & xJikantaiNm & "'"
			xSql = xSql & "," & xKyakuSu & "," & xUriageKin & "," & xKyakuSuR & "," & xUriagekinR
			xSql = xSql & "," & apRuikeiFlg & ",'" & apstrDateF_F & "','" & apstrDateT_T & "')"
			
			if Not(cfExecSql(xSql)) then
				objConn.RollBackTrans
				call asErrorHTML(99)
				exit function
			end if
		end if
	next

'メニュー部門別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xSql = "INSERT INTO WA_FCﾒﾆｭｰ部門売上 (SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,金額,合計金額,累計表示区分,対象期間F,対象期間T)"
	xSql = xSql & " SELECT '" & SESSION.SESSIONID & "','" & pNow & "'"
	xSql = xSql & ",RIGHT('00000000'+CONVERT(VARCHAR,企業CD),9)+RIGHT('00000'+CONVERT(VARCHAR,店舗CD),5)"
	xSql = xSql & ",企業CD,'" & apstrSelKigyoNm & "',店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,SUM(売価金額),SUM(累計売価)," & apRuikeiFlg
	xSql = xSql & ",'" & apstrDateF_F & "','" & apstrDateT_T & "'"
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,SUM(売価金額) 売価金額,0 累計売価"
	xSql = xSql & " FROM " & xMenuTblNm 
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=M_店舗.企業CD"
	xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=M_店舗.店舗CD"
	xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	xSql = xSql & " GROUP BY " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
	xSql = xSql & "          ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
	if cint(apRuikeiFlg)=0 then	'累計表示有り
		xSql = xSql & " UNION SELECT " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
		xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,0 売価金額,SUM(売価金額) 累計売価"
		xSql = xSql & " FROM " & xMenuTblNm 
		xSql = xSql & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=M_店舗.企業CD"
		xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=M_店舗.店舗CD"
		xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & xUriRuiDateF & "' AND '" & xUriRuiDateT & "'"
		xSql = xSql & " GROUP BY " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
		xSql = xSql & "          ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
	end if
	xSql = xSql & ") WK_ﾒﾆｭｰ"
	xSql = xSql & " GROUP BY 企業CD,店舗CD,店舗名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	
	xCnt=0
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
	
	if xCnt>0 then
		'ﾃﾞｰﾀ有り
		apDataFlg=true
		objConn.CommitTrans
	else
		objConn.RollBackTrans
	end if
	
	asWkCreate=true

end function
%>

<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>


<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErrCd) 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ

	if cint(pErrCd)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
	end if
	
	'エラー分別
	select case pErrCd
	case 0
		xMsg = "検索データはありませんでした"
	case 1
		xMsg = "売上基本マスタがありませんでした"
	case else
		xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆
	
'HTML作成
%>

<body onload="ajPrevOn();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
