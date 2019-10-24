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
Dim apstrSelKigyoCd				'選択企業CD
Dim aplngSelKigyoCd				'検索対象企業CD
Dim apstrSelKigyoNm				'検索対象企業名称
Dim aplngGyotaiCd				'業態CD
Dim apstrTenpoData				'選択店舗データ
Dim aplngTenpoCd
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
Dim agstrTblData()
Dim aglngTotalData

Dim apDataFlg	
Dim apintPrevFlg

Dim xStatus						'ｽﾃｰﾀｽ表示回数(ｶｳﾝﾄﾀﾞｳﾝ)
	
Const agHYOJI_GRAPH   = "0"		'検索結果表示：グラフ（金額・数量）
Const agHYOJI_PREVIEW = "1"		'検索結果表示：プレビュー
Const agHYOJI_GRAPH_HI= "2"		'検索結果表示：グラフ（構成比）

	'メイン
	call asMain

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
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
	
	apstrOutPut = Request("rdoJikan")		'表示区分
	
	apintPrevFlg = Request("hidPrevFlg")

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
	xSql = xSql & ",IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位)"

	xSql = xSql & ",M_店舗.店舗CD"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD,店舗CD FROM M_店舗 WHERE 店舗区分=0"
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
	xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD) M_店舗 "
	xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_売上業態基本"
	xSql = xSql & "   ON M_店舗.企業CD=M_売上業態基本.企業CD"
	xSql = xSql & "  AND M_店舗.業態CD=M_売上業態基本.業態CD"
	xSql = xSql & " LEFT JOIN M_売上基本"
	xSql = xSql & "   ON M_店舗.企業CD=M_売上基本.企業CD"
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD,M_店舗.店舗CD"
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
		aplngTenpoCd=xTaisyoKigyo(56,xIdx)
		xBunseki=apstrBunseki
		apstrBunseki=xTaisyoKigyo(55,xIdx)
		xOutPut=apstrOutPut
		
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
			for xCol=0 to 47
				if cint(apstrOutSort(xCol,0))<>cint(xOutSort(xCol,0)) then
					apGokeiFlg=0
					exit for
				end if
			next
		end if
		
		if apintPrevFlg="1" then
		'レポート	
			'SQL文作成
			if Not(asWkCreate(apstrNow)) then	
				call asErrorHTML(99)
				exit sub
			end if
		else
		'グラフ
			if cint(apGokeiFlg)=1 then
				if xIdx=xCnt-1 then
					if Not(afCreateGrf()) then exit sub
				end if
			else
			'基本マスタ関連に相違あり
				call asErrorHTML(2)
				exit sub
			end if
		end if	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		xWK_KigyoCd = aplngSelKigyoCd
	next
		
	if cstr(apGokeiFlg)="1" and left(apstrTenpoData,8)="NOSELECT" and apintPrevFlg="1" then
		if Not(afTotalSQL) then
			call asErrorHTML(99)
			exit sub
		end if		
	end if

	if Not(apDataFlg) then
		call asErrorHTML(0)
		exit sub
	end if
	
	if apintPrevFlg="1" then
		'レポート表示
		if afOpenRpt() = false then exit sub
	else
		call asEditHTML_Graph
		call csChartColorChange
	end if
	
end sub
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
Dim xIdx			'ループカウンタ
	
Dim xKyakusuGokei	'合計客数
Dim xKyakusuGokei_Z	'合計客数・前年
Dim xKingakuGokei	'合計金額
Dim xKingakuGokei_Z	'合計金額・前年

Dim xMaxCnt			'時間帯数
Dim Chart
Dim Font
Dim Toolbar

Dim xGrfTitle
Dim xSearch
Dim xTenpo

	Select Case cstr(apintJyoken)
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
	
	if cstr(apstrOutPut) = "1" then 
		xSearch = xSearch & "(来店時間-"
	else
		xSearch = xSearch & "(精算時間-"
	end if
	
	Select case cstr(Request("rdoSort"))
	Case "1"
		xSearch = xSearch & "客数順)"
	Case "2"
		xSearch = xSearch & "金額順)"
	Case "3"
		xSearch = xSearch & "時間順)"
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

	'-------------------------- ins-end Rev 1.4.0 -------------------------
	
	xMaxCnt = ubound(agstrTblData,2)
	xIdx = 0
	
	'①合計 -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH_HI) then 
	'■構成比
		xKyakusuGokei = 0
		xKyakusuGokei_Z = 0
		xKingakuGokei = 0
		xKingakuGokei_Z = 0
		
		'客数・売上金額の合計
		do until xIdx > xMaxCnt
			xKyakusuGokei = xKyakusuGokei + ccur(agstrTblData(2,xIdx))		'客数
			xKingakuGokei = xKingakuGokei + ccur(agstrTblData(3,xIdx))		'金額
			
			xKyakusuGokei_Z = xKyakusuGokei_Z + ccur(agstrTblData(4,xIdx))	'前年・客数
			xKingakuGokei_Z = xKingakuGokei_Z + ccur(agstrTblData(5,xIdx))	'前年・金額
			
			xIdx = xIdx + 1
		loop
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
'HTML文作成
%>
<body onload="ajPrevOn();">
	<center>
	
	<table width="90%">	
	<tr><td align="left">
	<font color="black">Ｘ軸：</font><font color="brown">時間帯</font>
<%	if (apintPrevFlg = agHYOJI_GRAPH) then %>
		<font color="black">　　Ｙ軸：</font><font color="blue">売上金額</font>
		<font color="black">　　Ｙ２軸：</font><font color="green">客数</font>
		</td>
		<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,1)">

<%	else%>
		<font color="black">　　Ｙ軸：</font><font color="blue">構成比（％）</font>
		</td>
		<td  align=right>	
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
	'★金額・客数
		Chart.Axis(1).Style = &H3828&
	end if
	
	'データの編集禁止
	chart.AllowDrag = False
	chart.AllowEdit = False
	
	'右クリックのメニュー【True：表示 False：非表示】◆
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
	Chart.OpenDataEx COD_VALUES,4,xMaxCnt + 1	'項目数=時間帯数、系列数=4

	'④Y軸、Y2軸を設定 -------------------------*
	'Y軸、Y2軸を設定	※データの転送まえに行う  
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・客数→Y2軸を使う場合のみY・Y2軸のどちらかの設定を行う
		Chart.Series(0).YAxis = AXIS_Y
		Chart.Series(1).YAxis = AXIS_Y
		Chart.Series(2).YAxis = AXIS_Y2
		Chart.Series(3).YAxis = AXIS_Y2
	end if


	'⑤データセット -------------------------*
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		for xIdx = 0 to xMaxCnt
			'第1データ系列（売上金額）
			Chart.ValueEx(0,xIdx) = agstrTblData(3,xIdx)
			'第2データ系列（前年金額）
			Chart.ValueEx(1,xIdx) = agstrTblData(5,xIdx)
			
			'第3データ系列（客数）
			Chart.ValueEx(2,xIdx) = agstrTblData(2,xIdx)
			'第4データ系列（前年客数）
			Chart.ValueEx(3,xIdx) = agstrTblData(4,xIdx)
		next
	else
	'■構成比
		for xIdx = 0 to xMaxCnt
	
			'第1データ系列（売上金額）
			if (xKingakuGokei = 0) then
				Chart.ValueEx(0,xIdx) = 0
			else
				Chart.ValueEx(0,xIdx) = ccur(agstrTblData(3,xIdx))/ ccur(xKingakuGokei) * 100
			end if
			
			'第2データ系列（前年金額） 
			if (xKingakuGokei_Z = 0) then
				Chart.ValueEx(1,xIdx) = 0
			else
				Chart.ValueEx(1,xIdx) = ccur(agstrTblData(5,xIdx))/ ccur(xKingakuGokei_Z) * 100
			end if
			
			'第3データ系列（客数）
			if (xKyakusuGokei = 0) then
				Chart.ValueEx(2,xIdx) = 0
			else
				Chart.ValueEx(2,xIdx) = ccur(agstrTblData(2,xIdx))/ ccur(xKyakusuGokei) * 100						
			end if
			
			'第4データ系列（前年客数）
			if (xKyakusuGokei_Z = 0) then
				Chart.ValueEx(3,xIdx) = 0
			else
				Chart.ValueEx(3,xIdx) = ccur(agstrTblData(4,xIdx))/ ccur(xKyakusuGokei_Z) * 100
			end if
		next
	end if
	
	'⑥通信チャネルCLOSE -------------------------*
	Chart.CloseData COD_VALUES

	'⑦グラフ -------------------------*
	Chart.Series(0).Gallery = BAR
	Chart.Series(1).Gallery = BAR
	Chart.Series(2).Gallery = LINES
	Chart.Series(3).Gallery = LINES
	
	Chart.Series(2).Border = True
	Chart.Series(3).Border = True
	
	'マーカの形状の設定
	Chart.Series(2).MarkerShape = MK_CIRCLE		'●
	Chart.Series(3).MarkerShape = MK_TRIANGLE	'▲

	'ｸﾞﾗﾌの色
	chart.OpenDataEx COD_COLORS,4,0
	chart.Color(0) = RGB(244,170,41)
	chart.Color(1) = RGB(0,63,113)
	chart.Color(2) = RGB(244,170,41)
	chart.Color(3) = RGB(0,63,113)
	chart.CloseData COD_COLORS
	
	'⑧X軸 -------------------------*
	'X軸ラベルを設定
	for xIdx = 0 to xMaxCnt
		Chart.Legend(xIdx) = left(cfSetSpace(agstrTblData(1,xIdx)),2) & "：" & right(cfSetSpace(agstrTblData(1,xIdx)),2)  
	next
	'X軸、Y軸のﾌｫﾝﾄを変更
	call asSetFont(Chart.Axis(AXIS_X).Font,10,false)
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

	'⑩Y2軸 -------------------------*
	'Y2軸の設定（ﾌｫﾝﾄ、文字色、Format、最小値設定）
	if (apintPrevFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		call asSetFont(Chart.Axis(AXIS_Y2).Font,10,false)
		Chart.Axis(AXIS_Y2).min = 0
		Chart.Axis(AXIS_Y2).Format = "#,##0"
		Chart.Axis(AXIS_Y2).TextColor = &H00008000&
	end if

	'⑪凡例ボックス -------------------------*
	'データ系列の凡例ボックスを表示
	Chart.SerLegBox = TRUE
	'凡例ボックスを下に表示
	Chart.SerLegBoxObj.Docked = TGFP_BOTTOM
	
	'データ系列のラベル
	Chart.SerLeg(0) = "売上金額" 
	Chart.SerLeg(1) = "前年金額" 
	Chart.SerLeg(2) = "客数" 
	Chart.SerLeg(3) = "前年客数" 
	
	'データ系列ラベルのフォントを変更
	call asSetFont(Chart.SerLegBoxObj.Font,10,True)

	'⑫タイトル -------------------------*
	'グラフタイトルを設定
	if (apintPrevFlg = agHYOJI_GRAPH) then 
		Chart.Title(CHART_TOPTIT) = "時間別売上（金額・客数）" + xGrfTitle
	else
		Chart.Title(CHART_TOPTIT) = "時間別売上（構成比）" + xGrfTitle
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

	<form action="../gar460/crw.asp" method="POST" name="frmcrw" onsubmit="return false" target="fraPreview">

		<% if (apintPrevFlg = agHYOJI_GRAPH) then %>
			<input type="button" value="構成比" style="HEIGHT: 22px; WIDTH: 70px" name="btnKiseihi" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidPrevFlg"	value="2">
		<% else %>
			<input type="button" value="金額・客数" style="HEIGHT: 22px; WIDTH: 70px" name="btnKingaku" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidPrevFlg"	value="0">
		<% end if %>

		<input type="hidden" name="rdoSort"				value="<% = Request("rdoSort") %>">
		<input type="hidden" name="rdoJyoken"			value="<% = apintJyoken %>">
		<input type="hidden" name="rdoJikan"			value="<% = apstrOutPut %>">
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
function afCreateGrf()
'************************************************************************
'*  関数名　　: function afCreateGrf() 
'*  版数　　　: 001
'*  機能概要　: 時間別売上よりﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xSta			'ｲﾝﾃﾞｯｸｽ
Dim xTenpoMSQL		'絞込用ｻﾌﾞｸｴﾘ
Dim xField			'時間出力ﾌｨｰﾙﾄﾞ (O：ｵｰﾀﾞｰ時間,S:精算時間)
Dim xJikanTblNm		'時間別売上ﾃｰﾌﾞﾙ名
Dim xFieldNm		'検索日付ﾌｨｰﾙﾄﾞ
Dim xZenF			'前年実績FROM
Dim xZenT			'前年実績TO
Dim xSpan
Dim xResult

	On error Resume next
	
	afCreateGrf=false
	
	if Request("hidNowTime")="" then
	
		'営業開始時間の取得
		for xIdx=0 to 47
			if cint(apstrOutSort(xIdx,0))=1 then
				xSta=xIdx
				exit for
			end if
		next
		
		'店舗絞込み(ｻﾌﾞｸｴﾘ)
	    xTenpoMSQL = " (SELECT 企業CD,店舗CD FROM M_店舗 "
		if apFcOwnerKigyoCd<>"" then
			xTenpoMSQL = xTenpoMSQL & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			if apstrSelKigyoCd<>"0" then
				xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & apstrSelKigyoCd 
			end if
		else
			xTenpoMSQL = xTenpoMSQL & " WHERE 企業CD=" & apstrSelKigyoCd 
		end if
		if left(apstrTenpoData,8)<>"NOSELECT" then
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		end if
		xTenpoMSQL = xTenpoMSQL & ") WK_店舗"

		
		if cint(apstrOutPut)=1 then
		'ｵｰﾀﾞｰ時間
			xField="O"
		else
		'精算時間
			xField="S"
		end if

		'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
		select case cint(apintJyoken)
		case 1,2	
		'年,月指定の場合
			xJikanTblNm = "A_月別時間売上F"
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
			xJikanTblNm  = "A_日別時間売上F"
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
		
		'データ存在チェック
		xSql = " SELECT * FROM" & xTenpoMSQL
		xSql = xSql & " INNER JOIN " & xJikanTblNm
		xSql = xSql & " ON WK_店舗.企業CD=" & xJikanTblNm & ".企業CD"
		xSql = xSql & " AND WK_店舗.店舗CD=" & xJikanTblNm & ".店舗CD"
		xSql = xSql & " WHERE " & xFieldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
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

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		Do
			if cint(apstrOutSort(xIdx,0))<>0 then
			'出力対象時間のみ処理
				xSql = " INSERT INTO WA_FC時間別売上 (SESSIONID,作成日時,企業CD,店舗CD,時間出力順,時間名称,客数,売上,累計客数,累計売上)"
				xSql = xSql & " SELECT '" & SESSION.SessionID & "','" & apstrNow & "'"
				xSql = xSql & ",99999999,99999," & apstrOutSort(xIdx,0) & ",'" & RIGHT("00" & int(xidx/2),2) & RIGHT("00" & (xidx/2-int(xidx/2))*60,2) & "'" 
				xSql = xSql & ",IsNull(SUM(当年客数),0),IsNull(SUM(当年売上),0),IsNull(SUM(前年客数),0),IsNull(SUM(前年売上),0)"
				xSql = xSql & " FROM" & xTenpoMSQL
			'当年実績ｻﾌﾞｸｴﾘ
				xSql = xSql & " LEFT JOIN (SELECT " & xJikanTblNm & ".企業CD," & xJikanTblNm & ".店舗CD"
				xSql = xSql & "            ,IsNull(SUM(" & xField & "客数),0) 当年客数,IsNull(SUM(" & xField & "金額),0) 当年売上"
				xSql = xSql & "            FROM " & xTenpoMSQL
				xSql = xSql & "            INNER JOIN " & xJikanTblNm
				xSql = xSql & "            ON WK_店舗.企業CD=" & xJikanTblNm & ".企業CD"
				xSql = xSql & "            AND WK_店舗.店舗CD=" & xJikanTblNm & ".店舗CD"
				xSql = xSql & "            WHERE " & xFieldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
				if cint(apstrBunseki)=1 then
					xSql = xSql & " AND 時間=" & int(xidx/2) 
					if (xidx/2-int(xidx/2))*60=30 then
						xSql = xSql & " AND 分>=30" 
					else
						xSql = xSql & " AND 分<30" 
					end if	
				else
					xSql = xSql & " AND 時間=" & int(xidx/2)
				end if
				xSql = xSql & "           GROUP BY " & xJikanTblNm & ".企業CD," & xJikanTblNm & ".店舗CD) WK_当年"
				xSql = xSql & " ON WK_店舗.企業CD=WK_当年.企業CD"
				xSql = xSql & " AND WK_店舗.店舗CD=WK_当年.店舗CD"
			'前年実績ｻﾌﾞｸｴﾘ
				xSql = xSql & " LEFT JOIN (SELECT " & xJikanTblNm & ".企業CD," & xJikanTblNm & ".店舗CD"
				xSql = xSql & "            ,IsNull(SUM(" & xField & "客数),0) 前年客数,IsNull(SUM(" & xField & "金額),0) 前年売上"
				xSql = xSql & "            FROM " & xTenpoMSQL
				xSql = xSql & "            INNER JOIN " & xJikanTblNm
				xSql = xSql & "            ON WK_店舗.企業CD=" & xJikanTblNm & ".企業CD"
				xSql = xSql & "            AND WK_店舗.店舗CD=" & xJikanTblNm & ".店舗CD"
				xSql = xSql & "            WHERE " & xFieldNm & " BETWEEN '" & xZenF & "' AND '" & xZenT & "'"
				if cint(apstrBunseki)=1 then
					xSql = xSql & " AND 時間=" & int(xidx/2) 
					if (xidx/2-int(xidx/2))*60=30 then
						xSql = xSql & " AND 分>=30" 
					else
						xSql = xSql & " AND 分<30" 
					end if	
				else
					xSql = xSql & " AND 時間=" & int(xidx/2)
				end if
				xSql = xSql & "           GROUP BY " & xJikanTblNm & ".企業CD," & xJikanTblNm & ".店舗CD) WK_前年"
				xSql = xSql & " ON WK_店舗.企業CD=WK_前年.企業CD"
				xSql = xSql & " AND WK_店舗.店舗CD=WK_前年.店舗CD"

				objConn.execute xSql
				
				if err<>0 then
					call asErrorHTML(99)
					exit function
				end if
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				
			end if
			xIdx=cint(xIdx)+(2-cint(apstrBunseki))	'時分単位は1Step,時間単位は2Step
			if xIdx>47 then
				xIdx=0
			end if
		Loop until xIdx=xSta

	end if
	
	xSql = "SELECT 時間出力順,時間名称,客数,売上,累計客数,累計売上,店舗名称 " _
			 & "FROM WA_FC時間別売上 " _
			 & "WHERE SESSIONID = '" & SESSION.SessionID & "' " _
			 & "and 作成日時 = '" & apstrNow & "' "

	select case Request("rdoSort")
	case 1 '客数順
		xSql = xSql & "ORDER BY 客数 desc,時間出力順"
	case 2 '金額順
		xSql = xSql & "ORDER BY 売上 desc,時間出力順"
	case 3 '時間順
		xSql = xSql & "ORDER BY 時間出力順"
	end select
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,false)
	select case xResult	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'該当データ無し時の処理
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
	
	xRepSQL = " SELECT 企業CD,企業名称,店舗CD,店舗名称,MAX(日数) 日数,天候,SESSIONID,作成日時,FCKEY,対象期間F,対象期間T"
	xRepSQL = xRepSQL & " FROM WA_FC時間別売上" 
	xRepSQL = xRepSQL & " WHERE 作成日時 = '" & apstrNow & "'"
	xRepSQL = xRepSQL & " AND SESSIONID = '" & SESSION.SessionID & "'"
	xRepSQL = xRepSQL & " GROUP BY 企業CD,企業名称,店舗CD,店舗名称,SESSIONID,作成日時,FCKEY,天候,対象期間F,対象期間T"
	xRepSQL = xRepSQL & " ORDER BY FCKEY"
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
		
		Set rptServer = CreateObject (AR_GAR460 & ".ReportServer")
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
		iWhichRpt = CInt(Request.QueryString("cboReport"))

		rptServer.Report = CInt(RPT_GAR030)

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
		rptServer.gar030_Sort         = Request("rdoSort")
		rptServer.gar030_Tjun         = Request("rdoJikan")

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
	xSql = xSql & ",組数,客数,売上,人件費,日数)"
	xSql = xSql & " SELECT SESSIONID,作成日時,'99999999999999',99999999,'',99999,0,''"
	xSql = xSql & ",時間出力順,時間帯出力順,時間名称,時間帯名称,累計表示区分,対象期間F,対象期間T"
	xSql = xSql & ",SUM(組数),SUM(客数),SUM(売上),SUM(ROUND(人件費+0.499,0)),SUM(日数)"
	xSql = xSql & " FROM WA_FC時間別売上"
	xSql = xSql & " WHERE SESSIONID='" & SESSION.SESSIONID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrNow & "'"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,時間出力順,時間帯出力順,時間名称,時間帯名称,累計表示区分,対象期間F,対象期間T"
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
Dim xKumiSu			'組数
Dim xUriageKin		'売上金額
Dim xNissu			'売上日数
Dim xJinkenhi		'人件費

Dim xJikanTblNm		'時間別売上ﾃｰﾌﾞﾙ名
Dim xKeihiTblNm		'時間別人件費ﾃｰﾌﾞﾙ名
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
		xKeihiTblNm = "B_月別時間別人件費"
		xNissu = "MAX(売上件数)"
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
		xKeihiTblNm  = "B_日別時間別人件費"
		xFieldNm     = "売上日"
        xUriRuiDateF = apstrRuikeiDateF
        xUriRuiDateT = apstrRuikeiDateT
	end select
	
	'共通項目
    xUriDateF = apstrDateF
    xUriDateT = apstrDateT        
	
	'店舗絞込み(ｻﾌﾞｸｴﾘ)
'    xTenpoMSQL = "SELECT 店舗CD FROM M_店舗" 
'	xTenpoMSQL = xTenpoMSQL & " WHERE 企業CD=" & aplngSelKigyoCd 
'	xTenpoMSQL = xTenpoMSQL & " AND 業態CD=" & aplngGyotaiCd 
'	if left(aplngTenpoCd,8)<>"NOSELECT" then
'		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & aplngTenpoCd & ")"
'	end if
'	if apFcOwnerKigyoCd<>"" then
'		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'	end if

'時間別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

    '◆ SQL文作成 ◆
	xSql =        " SELECT TBL_時間.企業CD,'" & apstrSelKigyoNm & "'" 
	xSql = xSql & ",TBL_時間.店舗CD,M_店舗.店舗名称"
	
	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
    if (apintJyoken = 3) and (apstrDateF = apstrDateT) then
		xSql = xSql & ",TBL_天候.天候"
 	else
		xSql = xSql & ",0 AS 天候"
	end if
    
	'日計を抽出
	xSql = xSql & ",TBL_時間.時間,TBL_時間.分"
	if cint(apstrOutPut)=1 then
		xSql = xSql & ",TBL_時間.O組数,TBL_時間.O客数,TBL_時間.O金額"
	else
		xSql = xSql & ",TBL_時間.S組数,TBL_時間.S客数,TBL_時間.S金額"
	end if
	xSql = xSql & ",isNull(人件費,0),日数"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,時間,分"
	xSql = xSql & "              ,SUM(O組数) O組数,SUM(O客数) O客数,SUM(O金額) O金額,SUM(S組数) S組数,SUM(S客数) S客数,SUM(S金額) S金額"
	xSql = xSql & "       FROM (SELECT " & xJikanTblNm & ".企業CD," & xJikanTblNm & ".店舗CD"
	if cint(apstrBunseki)=0 then			
		xSql = xSql & ",時間,'00' 分"
	else
		xSql = xSql & ",時間,CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	end if
	xSql = xSql & "              ,O組数,O客数,O金額,S組数,S客数,S金額"
	xSql = xSql & "        FROM " & xJikanTblNm 
	xSql = xSql & "        WHERE 企業CD=" & aplngSelKigyoCd
	xSql = xSql & "          AND 店舗CD=" & aplngTenpoCd
	xSql = xSql & "          AND " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	xSql = xSql & "      ) WKTBL"
	xSql = xSql & " GROUP BY 企業CD,店舗CD,時間,分) TBL_時間"		
    if (apintJyoken = 3) and (apstrDateF = apstrDateT) then
		xSql = xSql & " LEFT JOIN (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,A_日別売上F.天候"
		xSql = xSql & "            FROM A_日別売上F" 
		xSql = xSql & "            WHERE 企業CD=" & aplngSelKigyoCd
		xSql = xSql & "              AND 店舗CD=" & aplngTenpoCd
		xSql = xSql & "              AND 売上日 BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "') TBL_天候"
		xSql = xSql & "   ON TBL_時間.企業CD=TBL_天候.企業CD"
		xSql = xSql & "  AND TBL_時間.店舗CD=TBL_天候.店舗CD"
	end if
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,時間,分,SUM(人件費) 人件費"
	xSql = xSql & "       FROM (SELECT " & xKeihiTblNm & ".企業CD," & xKeihiTblNm & ".店舗CD,人件費"
	if cint(apstrBunseki)=0 then			
		xSql = xSql & ",時間,'00' 分"
	else
		xSql = xSql & ",時間,CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	end if
	xSql = xSql & "        FROM " & xKeihiTblNm 
	xSql = xSql & "        WHERE 企業CD=" & aplngSelKigyoCd
	xSql = xSql & "          AND 店舗CD=" & aplngTenpoCd
	xSql = xSql & "          AND " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
	xSql = xSql & "      ) WKTBL"
	xSql = xSql & " GROUP BY 企業CD,店舗CD,時間,分) TBL_人件費"
	xSql = xSql & "  ON TBL_時間.企業CD=TBL_人件費.企業CD"	
	xSql = xSql & " AND TBL_時間.店舗CD=TBL_人件費.店舗CD"	
	xSql = xSql & " AND TBL_時間.時間=TBL_人件費.時間"	
	xSql = xSql & " AND TBL_時間.分=TBL_人件費.分"
	if cint(apintJyoken)<>3 then
		xSql = xSql & " LEFT JOIN (SELECT A_月別時間売上F.企業CD,A_月別時間売上F.店舗CD,MAX(売上件数) 日数 "
		xSql = xSql & "        FROM A_月別時間売上F"
		xSql = xSql & "        WHERE 企業CD=" & aplngSelKigyoCd
		xSql = xSql & "          AND 店舗CD=" & aplngTenpoCd
		xSql = xSql & "          AND " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
		xSql = xSql & "        GROUP BY A_月別時間売上F.企業CD," & xJikanTblNm & ".店舗CD"
		xSql = xSql & "      ) TBL_日数"
	else
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(売上日) 日数 "
		xSql = xSql & "        FROM (SELECT A_日別時間売上F.企業CD,A_日別時間売上F.店舗CD,売上日"
		xSql = xSql & "              FROM A_日別時間売上F"
		xSql = xSql & "              WHERE 企業CD=" & aplngSelKigyoCd
		xSql = xSql & "                AND 店舗CD=" & aplngTenpoCd
		xSql = xSql & "                AND " & xFieldNm & " BETWEEN '" & xUriDateF & "' AND '" & xUriDateT & "'"
		xSql = xSql & "        GROUP BY A_日別時間売上F.企業CD,A_日別時間売上F.店舗CD,売上日) WK_日数"
		xSql = xSql & "      GROUP BY 企業CD,店舗CD) TBL_日数"
	end if
	xSql = xSql & "  ON TBL_時間.企業CD=TBL_日数.企業CD"	
	xSql = xSql & " AND TBL_時間.店舗CD=TBL_日数.店舗CD"	
    xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "  ON TBL_時間.企業CD=M_店舗.企業CD"	
	xSql = xSql & " AND TBL_時間.店舗CD=M_店舗.店舗CD"	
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
		
	for xRow=0 to ubound(xJikanData,2)
		xTenko=xJikanData(4,xRow)
		xKyakuSu=xJikanData(8,xRow)
		xKumiSu=xJikanData(7,xRow)
		xUriageKin=xJikanData(9,xRow)
		xNissu=xJikanData(11,xRow)
		xJinkenhi=xJikanData(10,xRow)
		xOutSort=apstrOutSort(cint(xJikanData(5,xRow))*2+Int(cint(xJikanData(6,xRow))/30),0)
		xJikanNm=xJikanData(5,xRow) & "時" & RIGHT("00" & xJikanData(6,xRow),2) & "分台"
		xJikantaiNm=""
		if cint(xOutSort)<>0 then
			xOutSort2=0
			for xIdx=0 to xDataCnt-1
				if RIGHT("00" & xJikantaiTbl(1,xIdx),2)>RIGHT("00" & xJikantaiTbl(3,xIdx),2) then
					if (RIGHT("00" & xJikantaiTbl(1,xIdx),2) & RIGHT("00" & xJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) _
					 Or (RIGHT("00" & xJikantaiTbl(3,xIdx),2) & RIGHT("00" & xJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) then
						xJikantaiNm=xJikantaiTbl(5,xIdx)
						xOutSort2=xJikantaiTbl(0,xIdx)
					end if
				else
					if (RIGHT("00" & xJikantaiTbl(1,xIdx),2) & RIGHT("00" & xJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) _
					 And (RIGHT("00" & xJikantaiTbl(3,xIdx),2) & RIGHT("00" & xJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xJikanData(5,xRow),2) & RIGHT("00" & xJikanData(6,xRow),2)) then
						xJikantaiNm=xJikantaiTbl(5,xIdx)
						xOutSort2=xJikantaiTbl(0,xIdx)
					end if
				end if
			next
			
			'WKに挿入	
			xSql = " INSERT INTO WA_FC時間別売上 ("
			xSql = xSql & " SESSIONID,作成日時,FCKEY,企業CD,企業名称,店舗CD,店舗名称,天候"
			xSql = xSql & ",時間出力順,時間名称,時間帯出力順,時間帯名称"
			xSql = xSql & ",組数,客数,売上,日数,人件費,対象期間F,対象期間T) VALUES "
			xSql = xSql & "('" & SESSION.SESSIONID & "','" & pNow & "'" 
			xSql = xSql & ",'" & RIGHT("000000000" & aplngSelKigyoCd,9) & RIGHT("00000" & xJikanData(2,xRow),5) & "'"
			xSql = xSql & "," & aplngSelKigyoCd & ",'" & apstrSelKigyoNm & "'"
			xSql = xSql & "," & xJikanData(2,xRow) & ",'" & xJikanData(3,xRow) & "'"
			xSql = xSql & "," & xTenko & "," & xOutSort & ",'" & xJikanNm & "'"
			xSql = xSql & "," & xOutSort2 & ",'" & xJikantaiNm & "'"
			xSql = xSql & "," & xKumiSu & "," & xKyakuSu & "," & xUriageKin 
			xSql = xSql & "," & xNissu & "," & xJinkenhi 
			xSql = xSql & ",'" & apstrDateF_F & "','" & apstrDateT_T & "')"
			
			if Not(cfExecSql(xSql)) then
				call asErrorHTML(99)
				exit function
			end if
		end if
	next

	apDataFlg=true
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
	case 2
		xMsg = "売上基本マスタに相違があるため表示できません。<br>同一条件(基本マスタ)で絞り込んでください"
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
