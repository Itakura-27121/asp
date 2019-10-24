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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: レポートのプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/05/24 Ver 001 版数を001とする  by 山村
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
	parent.fraCommand.imgGraph.disabled=false;
	parent.fraCommand.imgGraph.src="../images/graph.gif";
}

//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apstrNow					'ﾌﾟﾚﾋﾞｭｰ押下時間
Dim apFcOwnerKigyoCd			'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apintJyoken					'引継検索条件【1:年度 2:月度 3:日】
Dim apintSort					'引継ソート順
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
Dim apintPrevFlg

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

Dim agstrTblData()
Dim aglngTotalData
	
Dim apstrSql					'SQL文
Dim apDataFlg	

Const agHYOJI_GRAPH   = "0"		'検索結果表示：グラフ（金額・数量）
Const agHYOJI_PREVIEW = "1"		'検索結果表示：プレビュー
Const agHYOJI_GRAPH_HI= "2"		'検索結果表示：グラフ（構成比）
	
	'メイン
	call asMain
	'DB接続解除
	call cfCloseDatabase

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
'************************************************************************
Dim xSql				'SQL
Dim xResult				'検索結果
Dim xCnt				'検索結果件数
Dim xTaisyoKigyo()		'対象企業(FCｻﾞｰ)
Dim xIdx				'ｲﾝﾃﾞｯｸｽ
Dim xCol				'ｲﾝﾃﾞｯｸｽ
Dim xWkMax				'MAX値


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
	if Request("hidNowTime")="" then
		apstrNow=Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")	
	else
		apstrNow=Request("hidNowTime")
	end if

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrNow)
	end if

	'引継企業CD
	if Request("hidFcKbn")<>"0" then
		'引継企業CD
		apFcOwnerKigyoCd = Session("wk_ComCD")
	end if
'	apFcOwnerKigyoCd = Session("wk_ComCD")
	'引継検索条件【1:年度 2:月度 3:日】
	apintJyoken = cint(Request("rdoJyoken"))
	'引継ソート順
	apintSort =  cint(Request("rdoSort"))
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
	apintPrevFlg = Request("hidPrevFlg")

	'変数初期化
	apDataFlg = false	
	apstrDateF_F = ""
	apstrDateT_T = ""
	apGokeiFlg = "1"
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称"
	xSql = xSql & " FROM M_企業"
'    xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
    xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
	if apFcOwnerKigyoCd<>"" then
		xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	end if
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
		call asErrorHTML(0)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit sub
	end select	

	'対象企業分ループ
	for xIdx=0 to xCnt-1	

		'◆ メイン処理 ◆
		apstrKessanD=xTaisyoKigyo(1,xIdx)
		apstrKessanM=xTaisyoKigyo(2,xIdx)
		apintGetudoFlg=xTaisyoKigyo(3,xIdx)
		apintNendoFlg=xTaisyoKigyo(4,xIdx)
		aplngSelKigyoCd=xTaisyoKigyo(0,xIdx)
		apstrSelKigyoNm=xTaisyoKigyo(5,xIdx)
		
		'対象日付・累積日付を取得
		if Not(afGetHiduke()) then exit sub
					
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		if Request("hidPrevFlg")="1" then
		'帳票
			'SQL文作成
			if Not(asWkCreate(apstrNow)) then	
				call asErrorHTML(99)
				exit sub
			end if
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	next
	
	if Request("hidPrevFlg")="1" then
	'帳票
		if cstr(apGokeiFlg)="1" and left(apstrTenpoData,8)="NOSELECT" then
			if Not(afTotalSQL) then
				call asErrorHTML(99)
				exit sub
			end if		
		end if
	else
		if Not(afCreateGrf) then exit sub
	end if

	if Not(apDataFlg) then
		call asErrorHTML(0)
		exit sub
	end if
	
	if Request("hidPrevFlg")="1" then
		'レポート表示
		if afOpenRpt() = false then exit sub
	else
		call asEditHTML_Graph
		call csChartColorChange
	end if
	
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
	
	xRepSQL = " SELECT * FROM WA_FCﾒﾆｭｰ部門売上" 
	xRepSQL = xRepSQL & " WHERE 作成日時 = '" & apstrNow & "'"
	xRepSQL = xRepSQL & " AND SESSIONID = '" & SESSION.SessionID & "'"
	xRepSQL = xRepSQL & " ORDER BY FCKEY"
	Select case cint(apintSort)
	case 1
		xRepSQL = xRepSQL & " ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 2
		xRepSQL = xRepSQL & " ,数量 DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 3
		xRepSQL = xRepSQL & " ,金額 DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 4
		xRepSQL = xRepSQL & " ,粗利 DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	end select
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
		
		Set rptServer = CreateObject (AR_GAR470 & ".ReportServer")
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
		iWhichRpt = CInt(Request.QueryString("cboReport"))

		rptServer.Report = CInt(RPT_GAR040)

		rptServer.EnhancedLogging = False
		rptServer.RptPath = RPT_OUTPUT_PATH
		
		rptServer.SQL = xRepSQL
		
		'ﾊﾟﾗﾒｰﾀ指定(売上日報 GAR010,ﾒﾆｭｰ部門売上 GAR040と変数共有)
		rptServer.PagePtn             = Request("hidPage")
		rptServer.DatePtn             = Request("hidDate")
		rptServer.timePtn             = Request("hidTime")
		rptServer.gar040_KigyoCD      = apFcOwnerKigyoCd		'企業CD
		rptServer.gar040_KigyoNM      = Session("wk_ComName")	'企業名称
		rptServer.gar040_Taisyobi     = apstrHeader				'対象期間ヘッダ
		rptServer.gar040_Sort         = apintSort				'ソート順
		rptServer.gar040_TenkiFlg     = apintJyoken				'検索条件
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

	'ﾒﾆｭｰ部門別の総合計
	xSql = " INSERT INTO WA_FCﾒﾆｭｰ部門売上 ("
	xSql = xSql & " SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,天候,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,対象期間F,対象期間T"
	xSql = xSql & ",金額,合計金額,数量,合計数量,原価,粗利,合計粗利)"
	xSql = xSql & " SELECT WA_FCﾒﾆｭｰ部門売上.SESSIONID,WA_FCﾒﾆｭｰ部門売上.作成日時,'99999999999999',99999999,'',99999,0,''"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,対象期間F,対象期間T"
	xSql = xSql & ",SUM(金額),WK_全店計.合計金額,SUM(数量),WK_全店計.合計数量,SUM(原価),SUM(粗利),WK_全店計.合計粗利"
	xSql = xSql & " FROM WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & " LEFT JOIN (SELECT SESSIONID,作成日時,SUM(金額) 合計金額,SUM(数量) 合計数量,SUM(粗利) 合計粗利"
	xSql = xSql & "            FROM WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "            WHERE SESSIONID='" & SESSION.SESSIONID & "'"
	xSql = xSql & "              AND 作成日時='" & apstrNow & "'"
	xSql = xSql & "            GROUP BY SESSIONID,作成日時"
	xSql = xSql & "            ) WK_全店計"
	xSql = xSql & "   ON WA_FCﾒﾆｭｰ部門売上.SESSIONID=WK_全店計.SESSIONID"
	xSql = xSql & "  AND WA_FCﾒﾆｭｰ部門売上.作成日時=WK_全店計.作成日時"
	xSql = xSql & " WHERE WA_FCﾒﾆｭｰ部門売上.SESSIONID='" & SESSION.SESSIONID & "'"
	xSql = xSql & "   AND WA_FCﾒﾆｭｰ部門売上.作成日時='" & apstrNow & "'"
	xSql = xSql & " GROUP BY WA_FCﾒﾆｭｰ部門売上.SESSIONID,WA_FCﾒﾆｭｰ部門売上.作成日時,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	xSql = xSql & "         ,WK_全店計.合計金額,WK_全店計.合計数量,WK_全店計.合計粗利,対象期間F,対象期間T"
	objconn.execute xSql
	
	if err<>0 then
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
'************************************************************************
	
'◆ 変数宣言 ◆
Dim xCnt
Dim xSql
Dim xResult
Dim xDataCnt
Dim xIdx 
Dim xTimeIdx
Dim xRow

Dim xTenko			'天候
Dim xKyakuSu		'客数
Dim xKyakuSuR		'客数累計
Dim xUriageKin		'売上金額
Dim xUriagekinR		'売上金額累計

Dim xMenuTblNm		'ﾒﾆｭｰ別売上ﾃｰﾌﾞﾙ名
Dim xFieldNm		'検索日付ﾌｨｰﾙﾄﾞ
Dim xTenpoMSQL		'絞込み店舗マスタSQL
Dim xUriDateF		'対象日付FROM
Dim xUriDateT		'対象日付TO
Dim xUriRuiDateF	'累計日付FROM
Dim xUriRuiDateT	'累計日付TO

On error Resume next

	asWkCreate = false

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	select case cint(apintJyoken)
	case 1,2	
	'年,月指定の場合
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
	xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & aplngSelKigyoCd 
	if left(apstrTenpoData,8)<>"NOSELECT" then
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	end if
	xTenpoMSQL = xTenpoMSQL & ") M_店舗"
	
'   xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'	if left(apstrTenpoData,8)<>"NOSELECT" then
'		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
'	end if
'	xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & aplngSelKigyoCd & ") M_店舗 "

'メニュー部門別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xSql = "INSERT INTO WA_FCﾒﾆｭｰ部門売上 (SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,金額,数量,原価,粗利"
	xSql = xSql & ",合計金額,合計数量,合計粗利,対象期間F,対象期間T)"
	xSql = xSql & " SELECT '" & SESSION.SESSIONID & "','" & pNow & "'"
	xSql = xSql & ",RIGHT('00000000'+CONVERT(VARCHAR,WK_ﾒﾆｭｰ.企業CD),9)+RIGHT('00000'+CONVERT(VARCHAR,WK_ﾒﾆｭｰ.店舗CD),5)"
	xSql = xSql & ",WK_ﾒﾆｭｰ.企業CD,'" & apstrSelKigyoNm & "',WK_ﾒﾆｭｰ.店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,SUM(売価金額),SUM(数量),SUM(原価金額),SUM(売価金額)-SUM(原価金額)"
	xSql = xSql & ",売価合計金額,数量合計,売価合計金額-原価合計金額,'" & apstrDateF_F & "','" & apstrDateT_T & "'"
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,SUM(売価金額) 売価金額,SUM(数量) 数量,SUM(原価金額) 原価金額"
	xSql = xSql & " FROM " & xMenuTblNm 
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=M_店舗.企業CD"
	xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=M_店舗.店舗CD"
	xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	xSql = xSql & " GROUP BY " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD,店舗名称"
	xSql = xSql & "          ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
	xSql = xSql & ") WK_ﾒﾆｭｰ"
	xSql = xSql & " LEFT JOIN (SELECT " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD"
	xSql = xSql & ",SUM(売価金額) 売価合計金額,SUM(数量) 数量合計,SUM(原価金額) 原価合計金額"
	xSql = xSql & " FROM " & xMenuTblNm 
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=M_店舗.企業CD"
	xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=M_店舗.店舗CD"
	xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	xSql = xSql & " GROUP BY " & xMenuTblNm & ".企業CD," & xMenuTblNm & ".店舗CD) WK_ﾒﾆｭｰ売上合計"
	xSql = xSql & " ON  WK_ﾒﾆｭｰ.企業CD=WK_ﾒﾆｭｰ売上合計.企業CD"
	xSql = xSql & " AND WK_ﾒﾆｭｰ.店舗CD=WK_ﾒﾆｭｰ売上合計.店舗CD"
	xSql = xSql & " GROUP BY WK_ﾒﾆｭｰ.企業CD,WK_ﾒﾆｭｰ.店舗CD,店舗名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	xSql = xSql & ",売価合計金額,数量合計,原価合計金額"
	
	xCnt=0
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
	
	if xCnt>0 then
		'ﾃﾞｰﾀ有り
		apDataFlg=true
	end if
	
	asWkCreate=true

end function
%>

<%
function afCreateGrf()
'************************************************************************
'*  関数名　　: function afOpenGrf() 
'*  版数　　　: 001
'*  機能概要　: 時間別売上よりﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/03 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xSta			'ｲﾝﾃﾞｯｸｽ
Dim xTenpoMSQL		'絞込用ｻﾌﾞｸｴﾘ
Dim xMenuTblNm		'ﾒﾆｭｰ売上ﾃｰﾌﾞﾙ名
Dim xFieldNm		'検索日付ﾌｨｰﾙﾄﾞ
Dim xZenF			'前年実績FROM
Dim xZenT			'前年実績TO
Dim xSpan
Dim xResult

	On error Resume next
	
	afCreateGrf=false
	
	if Request("hidNowTime")="" then
	
		'店舗絞込み(ｻﾌﾞｸｴﾘ)
	    xTenpoMSQL = " (SELECT 企業CD,店舗CD FROM M_店舗 WHERE 店舗区分=0"
		if apFcOwnerKigyoCd<>"" then
			xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
		end if
		if left(apstrTenpoData,8)<>"NOSELECT" then
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		end if
		if apstrSelKigyoCd<>"0" then
			xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & apstrSelKigyoCd 
		end if
		xTenpoMSQL = xTenpoMSQL & ") WK_店舗"

		'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
		select case cint(apintJyoken)
		case 1,2	
		'年,月指定の場合
			xMenuTblNm = "A_月別ﾒﾆｭｰF"
			if cint(apintJyoken)=1 then
				xFieldNm		= "売上年度"
				xZenF=clng(apstrDateF)-1
				xZenT=clng(apstrDateT)-1
			else
				xFieldNm		= "売上年月"
	 			xZenF=clng(left(apstrDateF,4))-1 & right(apstrDateF,3)
				xZenT=clng(left(apstrDateT,4))-1 & right(apstrDateT,3)
	       end if
		case 3
		'日指定の場合
			xMenuTblNm  = "A_日別ﾒﾆｭｰF"
			xFieldNm     = "売上日"
			xZenF=Dateadd("yyyy",-1,apstrDateF)
			xSpan=WeekDay(xZenF)-WeekDay(apstrDateF)
			if Abs(xSpan)<4 then
				xZenF=DateAdd("d",-xSpan,xZenF)
			else
				xZenF=DateAdd("d",7-xSpan,xZenF)
			end if
			xSpan=DateDiff("d",apstrDateF,apstrDateT)
			xZenT=Dateadd("d",xSpan,xZenF)
		end select
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'出力対象時間のみ処理
		xSql = "INSERT INTO WA_FCﾒﾆｭｰ部門売上 (SESSIONID,作成日時,FCKEY"
		xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,金額,数量,原価,粗利"
		xSql = xSql & ",合計金額,合計数量,合計原価,合計粗利,対象期間F,対象期間T,企業CD,店舗CD)"
        xSql = xSql & " SELECT '" & SESSION.SESSIONID & "','" & apstrNow & "','99999999999999'"
		xSql = xSql & ",WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
        xSql = xSql & ",当年金額,当年数量,当年原価,当年金額-当年原価"
		xSql = xSql & ",IsNull(前年金額,0),IsNull(前年数量,0),IsNull(前年原価,0),IsNull(前年原価,0)-IsNull(前年原価,0)" 
		xSql = xSql & ",'" & apstrDateF_F & "','" & apstrDateT_T & "',99999999,99999"
		xSql = xSql & " FROM"
		xSql = xSql & " (SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
		xSql = xSql & "  ,SUM(売価金額) 当年金額,SUM(数量) 当年数量,SUM(原価金額) 当年原価"
		xSql = xSql & " FROM " & xMenuTblNm 
		xSql = xSql & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=WK_店舗.企業CD"
		xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=WK_店舗.店舗CD"
		xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
		xSql = xSql & " GROUP BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称) WK_当年ﾒﾆｭｰ" 
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
		xSql = xSql & "  ,SUM(売価金額) 前年金額,SUM(数量) 前年数量,SUM(原価金額) 前年原価"
		xSql = xSql & " FROM " & xMenuTblNm 
		xSql = xSql & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & " ON  " & xMenuTblNm & ".企業CD=WK_店舗.企業CD"
		xSql = xSql & " AND " & xMenuTblNm & ".店舗CD=WK_店舗.店舗CD"
		xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & xZenF & "' AND '" & xZenT & "'"
		xSql = xSql & " GROUP BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称) WK_前年ﾒﾆｭｰ"
		xSql = xSql & " ON  WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & " AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称=WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & " AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
		xSql = xSql & " AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称=WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	
		objConn.execute xSql
				
		if err<>0 then
			call asErrorHTML(99)
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
						
	end if
	
	xSql = "SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	xSql = xSql & ",数量,合計数量,金額,合計金額,原価,合計原価"
	xSql = xSql & " FROM WA_FCﾒﾆｭｰ部門売上 "
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "' " 
	xSql = xSql & " AND 作成日時 = '" & apstrNow & "' "

	select case Request("rdoSort")
	case 1 '客数順
		xSql = xSql & "ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 2 '金額順
		xSql = xSql & "ORDER BY 数量 DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 3 '時間順
		xSql = xSql & "ORDER BY 金額 DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 4 '粗利順
		xSql = xSql & "ORDER BY (金額-原価) DESC,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	end select
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,false)
	select case xResult	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'該当データ無し時の処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー時
		call asErrorHTML(99)
		exit function	
	case else
	'HTML文作成
	end select

	apDataFlg=true

	afCreateGrf=true
		
end function
%>

<%
Sub asEditHTML_Graph()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Graph() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/01  Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx			'ループカウンタ
	
Dim aplngSuryoGokei		'合計数量
Dim aplngSuryoGokei_Z	'合計数量・前年
Dim aplngBaikaGokei		'合計売価
Dim aplngBaikaGokei_Z	'合計売価・前年

Dim aplngMaxCnt			'メニュー部門数
Dim Chart
Dim Font
Dim aplngMaxValueY		'最大値（Y軸）
Dim aplngMaxValueY2		'最大値（Y2軸）
Dim Toolbar

Dim xGrfTitle
Dim xSearch
Dim xTenpo

	Select Case apintJyoken
	Case "1"	'年度指定
		if apstrDateF = apstrDateT then
			xSearch = apstrDateT & "年度　"
		else
			xSearch = apstrDateF & "年度～" & apstrDateT & "年度　"
		end if
	Case "2"
		if apstrDateF = apstrDateT then
			xSearch = apstrDateT & "月度　"
		else
			xSearch = apstrDateF & "月度～" & apstrDateT & "月度　"
		end if
	Case "3"
		if apstrDateF = apstrDateT then
			xSearch = apstrDateT & "　"
		else
			xSearch = apstrDateF & "～" & apstrDateT & "　"
		end if
	end select
	
	Select case apintSort
	Case "1"
		xSearch = xSearch & "(コード順)"
	Case "2"
		xSearch = xSearch & "(数量順)"
	Case "3"
		xSearch = xSearch & "(金額順)"
	Case "4"
		xSearch = xSearch & "(粗利順)"
	End select	
	
	'グラフタイトル(店舗名称)設定
	'(全店舗選択)
	if left(apstrTenpoData,8)="NOSELECT" then
	'店舗選択無し
		if apstrSelKigyoCd="0" then
			xGrfTitle = " 【全店舗合計】 "
		else
			xGrfTitle = " 【" & apstrSelKigyoNm & " 合計】 "
		end if
	else
	'店舗選択有り
		xTenpo=Split(apstrTenpoData,",")
		if ubound(xTenpo)>0 then
			xGrfTitle = " 【合計】 "
		else
			xGrfTitle = " 【" & request("hidSelTenpoNm") & "】 "
		end if
	end if 

	xGrfTitle = xGrfTitle & xSearch
	
	aplngMaxCnt = ubound(agstrTblData,2)
	apintIdx = 0

	aplngMaxValueY  = 0
	aplngMaxValueY2 = 0
	
	'①合計 -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH_HI) then 
	'■構成比	
		aplngSuryoGokei = 0
		aplngBaikaGokei = 0
		aplngSuryoGokei_Z = 0
		aplngBaikaGokei_Z = 0
		
		'数量・売上金額の合計
		do until apintIdx > aplngMaxCnt
			aplngSuryoGokei = aplngSuryoGokei + ccur(cfsetzero(agstrTblData(4,apintIdx)))		
			aplngBaikaGokei = aplngBaikaGokei + ccur(cfsetzero(agstrTblData(6,apintIdx)))
			
			aplngSuryoGokei_Z = aplngSuryoGokei_Z + ccur(cfsetzero(agstrTblData(5,apintIdx))) 
			aplngBaikaGokei_Z = aplngBaikaGokei_Z + ccur(cfsetzero(agstrTblData(7,apintIdx))) 
			
			apintIdx = apintIdx + 1
			
		loop
		
	end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆

	
'HTML文作成
%>
<body onload="ajPrevOn();">
<center>

	<table width="90%">	
	<tr><td align="left">
	<font color="black">Ｘ軸：</font><font color="brown">メニュー部門</font>
<%	if (apintPrevFlg = agHYOJI_GRAPH) then %>
		<font color="black">　　Ｙ軸：</font><font color="blue">金額</font>
		<font color="black">　　Ｙ２軸：</font><font color="green">数量</font>
	</td>
	<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,3)">
<%	else%>
		<font color="black">　　Ｙ軸：</font><font color="blue">構成比（％）</font></td>
	<td align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,1)">
<%  end if%>
	</td></tr>
	</table>	
	
<%

	Set Chart = Server.CreateObject("ChartFX.WebServer")

	'②プロパティ -------------------------*
	'チャートの背景色を設定
	chart.RgbBk = RGB(255,255,255)
	chart.Rgb2DBk = RGB(255,255,255)
	
	'3Dモード=False
	Chart.Chart3D = False
	
	'グラフの種類を設定
	Chart.AxesStyle = CAS_FLATFRAME

	'Y2軸セット
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Axis(1).Style = &H3828&
	end if
	
	'データの編集禁止
	chart.AllowDrag = False
	chart.AllowEdit = False

	'右クリックのメニュー【True：表示 False：非表示】
	chart.ContextMenus = false
	'Propertiesﾀﾞｲｱﾛｸﾞを表示しない
	chart.DblClk 2,0
	'表示ｴﾘｱのResizeを禁止
	chart.AllowResize = false
	'ﾁｬｰﾄﾃﾞｰﾀの編集を禁止
	Chart.AllowDrag = False
	'ﾏｰｶのﾄﾞﾗｯｸﾞ機能を無効に設定
	Chart.AllowEdit = False	
	'General Settings
	Chart.CylSides = 32
	
	'ToolBar表示（Copy to clipboard,Zoom,Print Preview,Print機能）
	Chart.ToolBar = true
	Set Toolbar = Chart.ToolbarObj
	Toolbar.RemoveItems 2,0	
	Toolbar.RemoveItems 14,1	
	Toolbar.RemoveItems 2,4	
	
	'スクロール（True:スクロール有り）
	chart.Scrollable = True

	'③通信チャネルOPEN ダイナミックデータを転送 -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.OpenDataEx COD_VALUES,6,aplngMaxCnt + 1	'項目数=ﾒﾆｭｰ部門数、系列数=6
	else
	'■構成比
		Chart.OpenDataEx COD_VALUES,4,aplngMaxCnt + 1	'項目数=ﾒﾆｭｰ部門数、系列数=4
	end if

	'④Y軸、Y2軸を設定 -------------------------*
	'※データの転送まえに行う
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Series(0).YAxis = AXIS_Y
		Chart.Series(1).YAxis = AXIS_Y
		Chart.Series(2).YAxis = AXIS_Y
		Chart.Series(3).YAxis = AXIS_Y
		Chart.Series(4).YAxis = AXIS_Y2
		Chart.Series(5).YAxis = AXIS_Y2
	end if

	'⑤データセット -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		for apintIdx = 0 to aplngMaxCnt
	
			'第1データ系列（粗利）
			Chart.ValueEx(0,apintIdx) = ccur(agstrTblData(6,apintIdx)) - ccur(agstrTblData(8,apintIdx))
			'第2データ系列（原価）
			Chart.ValueEx(1,apintIdx) = cfsetzero(agstrTblData(8,apintIdx))
			
			'第3データ系列（粗利・前年）
			Chart.ValueEx(2,apintIdx) = ccur(agstrTblData(7,apintIdx)) - ccur(agstrTblData(9,apintIdx))
			'第4データ系列（原価・前年）
			Chart.ValueEx(3,apintIdx) = cfsetzero(agstrTblData(9,apintIdx))

			'第5データ系列（数量）
			Chart.ValueEx(4,apintIdx) = cfsetzero(agstrTblData(4,apintIdx))
			'第6データ系列（数量・前年）
			Chart.ValueEx(5,apintIdx) = cfsetzero(agstrTblData(5,apintIdx))

			'Y軸（売上金額）の最大値
			if (aplngMaxValueY < ccur(agstrTblData(6,apintIdx))) then
				aplngMaxValueY = ccur(agstrTblData(6,apintIdx))
			end if
			
			if (aplngMaxValueY < ccur(agstrTblData(7,apintIdx))) then
				aplngMaxValueY = ccur(agstrTblData(7,apintIdx))
			end if
			
			'Y2軸（数量）の最大値
			if (aplngMaxValueY2 < clng(agstrTblData(4,apintIdx))) then
				aplngMaxValueY2 = clng(agstrTblData(4,apintIdx))
			end if
			
			if (aplngMaxValueY2 < clng(agstrTblData(5,apintIdx))) then
				aplngMaxValueY2 = clng(agstrTblData(5,apintIdx))
			end if

		next
	else
	'■構成比
		for apintIdx = 0 to aplngMaxCnt
	
			'第1データ系列（売上金額）
			if (aplngBaikaGokei = 0) then
				Chart.ValueEx(0,apintIdx) = 0
			else
				Chart.ValueEx(0,apintIdx) = ccur(agstrTblData(6,apintIdx)) / ccur(aplngBaikaGokei) * 100
			end if
			
			'第2データ系列（売上金額・前年）
			if (aplngBaikaGokei_Z = 0) then
				Chart.ValueEx(1,apintIdx) = 0
			else
				Chart.ValueEx(1,apintIdx) = ccur(agstrTblData(7,apintIdx)) / ccur(aplngBaikaGokei_Z) * 100
			end if
			
			'第5データ系列（数量）
			if (aplngSuryoGokei = 0) then
				Chart.ValueEx(2,apintIdx) = 0
			else
				Chart.ValueEx(2,apintIdx) = ccur(agstrTblData(4,apintIdx))/ ccur(aplngSuryoGokei) * 100			
			end if
			
			'第6データ系列（数量・前年）
			if (aplngSuryoGokei_Z = 0) then
				Chart.ValueEx(3,apintIdx) = 0
			else
				Chart.ValueEx(3,apintIdx) = ccur(agstrTblData(5,apintIdx))/ ccur(aplngSuryoGokei_Z) * 100
			end if

		next
	end if
	
	'⑥通信チャネルCLOSE -------------------------*
	Chart.CloseData COD_VALUES

	'⑦グラフ -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Series(0).Gallery = BAR
		Chart.Series(1).Gallery = BAR
		Chart.Series(2).Gallery = BAR
		Chart.Series(3).Gallery = BAR
		Chart.Series(4).Gallery = LINES
		Chart.Series(5).Gallery = LINES
	
		Chart.Series(0).Stacked = False
		Chart.Series(1).Stacked = True
		Chart.Series(2).Stacked = False
		Chart.Series(3).Stacked = True
		Chart.Series(4).Stacked = False
		Chart.Series(5).Stacked = False

		Chart.Series(4).Border = True
		Chart.Series(5).Border = True
	
		'マーカの形状の設定
		Chart.Series(4).MarkerShape = MK_CIRCLE		'●
		Chart.Series(5).MarkerShape = MK_TRIANGLE	'▲
	
	else
	'■構成比
		Chart.Series(0).Gallery = BAR
		Chart.Series(1).Gallery = BAR
		Chart.Series(2).Gallery = LINES
		Chart.Series(3).Gallery = LINES
	
		Chart.Series(2).Border = True
		Chart.Series(3).Border = True
	
		'マーカの形状の設定
		Chart.Series(2).MarkerShape = MK_CIRCLE		'●
		Chart.Series(3).MarkerShape = MK_TRIANGLE	'▲
	
	end if

	'⑧X軸 -------------------------*
	'X軸ラベルを設定
	for apintIdx = 0 to aplngMaxCnt
		Chart.Legend(apintIdx) = cfSetSpace(agstrTblData(3,apintIdx))
	next
	
	'X軸、Y軸のﾌｫﾝﾄを変更
	call asSetFont(Chart.Axis(AXIS_X).Font,8,false)
	call asSetFont(Chart.Axis(AXIS_Y).Font,10,false)
	
	'X軸のラベルを「90度」回転
	Chart.Axis(AXIS_X).LabelAngle = 90	
	
	'X軸、Y軸の文字色設定
	Chart.Axis(AXIS_X).TextColor = &H00000080&
	Chart.Axis(AXIS_Y).TextColor = &H00800000&
	
	'⑨Y軸 -------------------------*
	'Y軸のFormat設定
	if (apintPrevFlg = agHYOJI_GRAPH) then
	'★金額・数量
		Chart.Axis(AXIS_Y).Format = "#,##0"
	else
	'■構成比
		Chart.Axis(AXIS_Y).Format = "#,##0.0"
	end if
	
	'Y軸の最小値設定 
	Chart.Axis(AXIS_Y).min = 0

	'Y軸の最大値設定 
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Axis(AXIS_Y).Max = aplngMaxValueY
	end if
	
	'⑩Y2軸 -------------------------*
	'Y2軸の設定（ﾌｫﾝﾄ、文字色、Format、最小値設定）
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		call asSetFont(Chart.Axis(AXIS_Y2).Font,10,false)
		Chart.Axis(AXIS_Y2).min = 0
		Chart.Axis(AXIS_Y2).Max = aplngMaxValueY2
		
		Chart.Axis(AXIS_Y2).Format = "#,##0"
		Chart.Axis(AXIS_Y2).TextColor = &H00008000&
	end if
		
	'⑪凡例ボックス -------------------------*
	'データ系列の凡例ボックスを表示
	Chart.SerLegBox = TRUE
	'凡例ボックスを下に表示
	Chart.SerLegBoxObj.Docked = TGFP_BOTTOM
	
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量	
		'データ系列のラベル
		Chart.SerLeg(0) = "粗利" 
		Chart.SerLeg(1) = "原価" 
		Chart.SerLeg(2) = "前年粗利" 
		Chart.SerLeg(3) = "前年原価" 
		Chart.SerLeg(4) = "売上数量" 
		Chart.SerLeg(5) = "前年売上数量" 
	
		'ｸﾞﾗﾌの色
		chart.OpenDataEx COD_COLORS,6,0
		chart.Color(0) = &H100002C&
		chart.Color(1) = &H1000016&
		chart.Color(2) = &H1000008&
		chart.Color(3) = &H100000E&
		chart.Color(4) = &H1000016&
		chart.Color(5) = &H100000B&
		chart.CloseData COD_COLORS	
	
	else
	'■構成比
		'データ系列のラベル
		Chart.SerLeg(0) = "売上金額" 
		Chart.SerLeg(1) = "前年売上金額" 
		Chart.SerLeg(2) = "売上数量" 
		Chart.SerLeg(3) = "前年売上数量" 
	
		'ｸﾞﾗﾌの色
		chart.OpenDataEx COD_COLORS,4,0
		chart.Color(0) = &H100002C&
		chart.Color(1) = &H1000008&
		chart.Color(2) = &H100000E&
		chart.Color(3) = &H100000B&
		chart.CloseData COD_COLORS	
	
	end if
	
	'データ系列ラベルのフォントを変更
	call asSetFont(Chart.SerLegBoxObj.Font,10,True)

	'⑫タイトル -------------------------*
	'グラフタイトルを設定
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量	
		Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（金額・数量）" + xGrfTitle
	else
	'■構成比
		Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（構成比）" + xGrfTitle
	end if
	'グラフタイトルのフォントを変更
	call asSetFont(Chart.TopFont,12,True)

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrNow)
	end if

%>

<%= chart.GetHtmlTag("90%","80%")  %>

<br>
	<form action="../gar470/crw.asp" method="POST" name="frmcrw" onsubmit="return false" target="fraPreview">
		<% if (apintPrevFlg = agHYOJI_GRAPH) then %>
			<input type="button" value="構成比" style="HEIGHT: 22px; WIDTH: 70px" name="btnTouroku" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidPrevFlg" value="2">
		<% else %>
			<input type="button" value="金額・数量" style="HEIGHT: 22px; WIDTH: 70px" name="btnTouroku" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidPrevFlg" value="0">
		<% end if %>
		<input type="hidden" name="rdoSort"				value="<% = Request("rdoSort") %>">
		<input type="hidden" name="rdoJyoken"			value="<% = apintJyoken %>">
		<input type="hidden" name="TaisyoFrom_Year"		value="<% = left(apstrDateF,4) %>">
		<input type="hidden" name="TaisyoFrom_Month"	value="<% = mid(apstrDateF,6,2) %>">
		<input type="hidden" name="TaisyoFrom_Day"		value="<% = right(apstrDateF,2) %>">
		<input type="hidden" name="TaisyoTo_Year"		value="<% = left(apstrDateT,4) %>">
		<input type="hidden" name="TaisyoTo_Month"		value="<% = mid(apstrDateT,6,2) %>">
		<input type="hidden" name="TaisyoTo_Day"		value="<% = right(apstrDateT,2) %>">
		<input type="hidden" name="selKigyoList"		value="<% = apstrSelKigyoCd %>">
		<input type="hidden" name="selTenpoList"		value="<% = apstrTenpoData %>">
		<input type="hidden" name="hidNowTime"		    value="<% = apstrNow %>">
		<input type="hidden" name="hidSelTenpoNm"		value="<% = request("hidSelTenpoNm") %>">
		<input type="hidden" name="hidFcKbn"			value="<% = request("hidFcKbn") %>">
		
	</form>

</center>
</body>
</html>
	
<%
end sub
%>

<%
sub asSetFont(apstrNm,apintSize,apblnBold)
'************************************************************************
'*  関数名　　: sub asSetFont()
'*  版数　　　: 001
'*  機能概要　: グラフのフォントの設定
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim Font

	Set Font = apstrNm 
	Font.Name = "ＭＳ Ｐゴシック"
	Font.Charset = 128 '日本語を設定
	Font.Size = apintSize
	Font.Bold = apblnBold

end sub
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
Dim xIdx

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
		xMsg = "売上基本マスタ(R)がありませんでした"
	case else
		xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください" & err.Description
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
