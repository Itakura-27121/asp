<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

-->
</script>
</head>

<%
    Response.Buffer = true 

'共通    
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt
	Dim agstrSQL
    Dim aglngKigyoCd                        '企業コード
    Dim agintKensakuJyouken                 '検索条件
    Dim aglngTenpoCd                        '店舗コード
    Dim aglngBumonCd                        '部門コード
    Dim aglngDaiBunruiCd                    '大分類コード
    Dim aglngTyuuBunruiCd                   '中分類コード
    Dim agstrNengetu						'検索年月度
    Dim agstrShime							'在庫締年月
    Dim agintKeisanKbn						'単価計算区分
    Dim agstrTankaField						'使用単価フィールド名
    Dim agstrSysDate						'システム日付
    Dim agintGetudoFlg
    Dim agintNendoFlg
    Dim agstrGetumatu						'対象月末日
    Dim agstrKessanD						'決算日
	Dim agstrKessanM						'決算月
	Dim agstrShimeni						'締日
    Dim agintNengetuFlg						'対象年月処理別
    Dim agstrHeader
    Dim agstrMZaikoFlg						'M_在庫ｺﾝﾄﾛｰﾙ存在判断Flg
    Dim agstrProcID
    Dim agintLogonKigyoCd					'ﾛｸﾞｲﾝ企業CD
	Dim agstrUserID							'ﾕｰｻﾞｰID
	Dim agstrKigyoData
	Dim agstrKigyoTenpoCSV
	Dim agintCnt
    
	call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xIdx

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'情報取得
	Call asGetParams
	
	'検索年月度の月末日取得
	If Not afGetMatubi() Then Exit Sub
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ", "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrSysDate)
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	For xIdx = 0 To UBound(agstrKigyoData)
		aglngKigyoCd = agstrKigyoData(xIdx)
		'存在チェック
		If afChkExist Then
			'ワーク作成
			If Not afCreateWkData Then
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
	Next
	
	Call csSetPGSTATUS_Bar(3)
	
	If agintCnt = 0 Then
		Call asErrorHTML(1)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'企業CDL、企業名称L、企業名称R更新
	If Not afUpdateWorkDataDisplayName Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'DB切断
	Call cfCloseDatabase
	
	Call csSetPGSTATUS_Bar(3)
	
	'帳票作成
	Call asCrtReport

End Sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ
	
	'ﾌﾟﾛｸﾞﾗﾑID
	agstrProcID = Right(Session("PROCID"),1)
    'ﾛｸﾞｲﾝﾕｰｻﾞID
    agstrUserID = Session("LogonID")
    '検索条件
    agintKensakuJyouken = Request("radKensakuJyouken")
    'ﾛｸﾞｲﾝ企業CD
    agintLogonKigyoCd = Session("wk_ComCD")
    
    '店舗コード&企業コード
    If Request("selTenpo") = "000000000000" Or Request("selTenpo") = "NOSELECT" Then
		agstrKigyoTenpoCSV = Request("AllTenpoCSV")
		If Request("selKigyo") = 0 Then
			agstrKigyoData = Split(Request("AllKigyoCSV"),",")
		Else
			agstrKigyoData = Split(Request("selKigyo"),",")
		End If
    Else
		agstrKigyoTenpoCSV = "'" & Request("selTenpo") & "'"
		If agstrProcID = "0" Then
			agstrKigyoData = Split(Session("wk_ComCD"),",")
		Else
			agstrKigyoData = Split(Left(Request("selTenpo"),8),",")
		End If
    End If
    
    '部門コード
    aglngBumonCd = Request("selBumon")
    
    '大分類コード
    aglngDaiBunruiCd = Request("selDaiBunrui")
    if aglngDaiBunruiCd = "" then
        aglngDaiBunruiCd = "NOSELECT"
    end if    
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    if aglngTyuuBunruiCd = "" then
        aglngTyuuBunruiCd = "NOSELECT"
    end if
    
	'システム日付を取得
	agstrSysDate = cfSetDatetime()
    
    '検索対象年月
    agstrNengetu = request("Taisho_Year") & "/" & right("00" & request("Taisho_Month"),2)
    
    '在庫締年月
    agstrShime = request("hidShime")
    
    '決算月日
    agstrKessanM = request("hidKessanM")
    agstrKessanD = request("hidKessanD")
    agstrShimeni = request("hidShimebi")
    
    '年度フラグ・月度フラグ
    agintNendoFlg = request("hidNendoFlg")
    agintGetudoFlg = request("hidGetudoFlg")
    
    '在庫ｺﾝﾄﾛｰﾙMの有無(0:あり1:なし)
    agstrMZaikoFlg = request("hidMZaikoFlg")
    
end sub

function afGetMatubi()
'************************************************************************
'*  関数名　　: function afGetMatubi() 
'*  版数　　　: 001
'*  機能概要　: 対象年月度の月末日取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim Temp
Dim apintF
Dim apintT
	
	afGetMatubi = false
	
	call csGetGetudoDate(agstrNengetu,agstrShimeni,agintGetudoFlg,Temp,agstrGetumatu)
	
	if agstrGetumatu = "" then
		Call csOutputLogTxt(err.number, "afGetMatubi(crw.asp):" & err.Description , "Error", SESSION("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	agstrHeader = left(agstrNengetu,4) & "年" & right(agstrNengetu,2) & "月度"
	agstrHeader = agstrHeader & " (" & format(Temp,"yyyy年mm月dd日") & " ～ " & format(agstrGetumatu,"yyyy年mm月dd日") & ")"
	
	afGetMatubi = true
	
end function

function afGetTanka()
'************************************************************************
'*  関数名　　: function afGetTanka() 
'*  版数　　　: 001
'*  機能概要　: 在庫単価計算区分取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	afGetTanka = false
	
	agstrSQL = "select 単価計算区分 from M_在庫ｺﾝﾄﾛｰﾙ where 企業CD = " & aglngKigyoCd
	select case cfGetSearchData(agstrSQL,agintKeisanKbn,False)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTanka(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		exit function
	end select
	
	afGetTanka = true
end function

function afChkExist()
'************************************************************************
'*  関数名　　: function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '戻り値            
	Dim apintFlg		'在庫or在庫履歴判断用フラグ
	Dim apTemp()
	
    afChkExist = false  
	
	apintFlg = 1		'デフォルト(在庫F指定)
	agintNengetuFlg = 0
	
	'単価計算区分取得
	if afGetTanka() = false then exit function
	
	if agstrMZaikoFlg = 0 then
		if format(agstrShime,"yyyy/mm") >= agstrNengetu then
			apintFlg = 0				'在庫履歴指定
		end if
		if format(dateadd("m",1,agstrShime),"yyyy/mm") = agstrNengetu then
			agintNengetuFlg = 1			'当月(在庫F指定)
		else
			agintNengetuFlg = 2			'翌月(在庫F指定)
		end if
	else
		agintNengetuFlg = 3			'入力月の当月＆入力月-1の翌月(在庫F指定)
	end if
	
	'SQL文作成
	apstrSQL = afCrtSQL(apintFlg)
    
    select case cfMkArraySearchData(apstrSQL,apstrResutl,apTemp,False)
    case SQL_SUCCESS
        if apstrResutl = 0 then
            exit function
        end if
    case SQL_DATA_NONE
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
        exit function
    end select
    
    afChkExist = true
    
end function

Sub asCrtReport()
'************************************************************************
'*  関数名　　: Sub asCrtReport() 
'*  版数　　　: 001
'*  機能概要　: レポートの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim apstrSQL                'SQL
	
	agstrSQL = "SELECT *"
	agstrSQL = agstrSQL & "," & agintKensakuJyouken & " as 検索条件"
	agstrSQL = agstrSQL & " FROM SVG_食材ロス一覧"
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & SESSION.SessionID & "'" 
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ggr170.xml"
	'データ抽出SQL
	xobjSvf.pSql = agstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSysDate)
	End If
	
	if bRunSuccess then ' 成功
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	else '<!-- rptServer.RunReport() 失敗 -->
		call SendRunReportError()
	end if
	
'	Set rptServer = Nothing

	call CloseAndCleanup()

end sub

function afCrtSQL(apintFlg)
'************************************************************************
'*  関数名　　: function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL            'SQL文
    Dim aplngIdx            'ループカウンタ
    Dim apblnWork           'ワーク 
    Dim apstrFieldNM
    Dim apstrFieldSnm
    Dim apstrFieldTnm
    Dim apstrYM
    Dim apstrTouZan
    Dim apstrYokuZan
    
    if apintFlg = 0 then
		if agintKeisanKbn = "0" then
			apstrFieldNM = "当月末最終仕入出庫単価"
			apstrFieldSnm = "前月末最終仕入単価"
			apstrFieldTnm = "当月末最終仕入単価"
		else
			apstrFieldNM = "当月末月別総平均単価"
			apstrFieldSnm = "前月末月別総平均単価"
			apstrFieldTnm = "当月末月別総平均単価"
		end if
		'存在チェック
		agstrSQl = "select TableAAA.*"
		agstrSQL = agstrSQL & ",M_単位.単位名称 from M_単位 right join "
		agstrSQL = agstrSQL & "(select"
		agstrSQL = agstrSQL & " '" & SESSION.SessionID & "' as SESSIONID"
		agstrSQL = agstrSQL & ",'" & agstrSysDate & "' as 作成日時"
		agstrSQL = agstrSQL & ",'" & agstrHeader & "' as 年月"
		agstrSQL = agstrSQL & ",G_在庫履歴F.企業CD"
		agstrSQL = agstrSQL & ",G_在庫履歴F.店舗CD,M_店舗.店舗名称"
		if agintKensakuJyouken = 1 then
			agstrSQL = agstrSQL & ",G_在庫履歴F.部門CD,M_部門.部門名称"
		else
			agstrSQL = agstrSQL & ",0 as 部門CD,'aaa' as 部門名称"
		end if
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称 IS NULL THEN '未設定' ELSE M_大分類.大分類名称 END AS 大分類名称"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称 IS NULL THEN '未設定' ELSE M_中分類.中分類名称 END AS 中分類名称"
		agstrSQL = agstrSQL & ",G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称"
		
		agstrSQL = agstrSQL & ",case when (SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		agstrSQL = agstrSQL & " - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")) = 0 then 0 else"
		
		agstrSQL = agstrSQL & " case when SUM(G_在庫履歴F.前月末棚卸数 + G_在庫履歴F.当月本部移動入庫数"
		agstrSQL = agstrSQL & " + G_在庫履歴F.当月移動入庫数 - G_在庫履歴F.当月移動出庫数 - G_在庫履歴F.当月末棚卸数) = 0 then 0 else"
		
		agstrSQL = agstrSQL & " (SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ") + SUM(convert(money,G_在庫履歴F.当月仕入入庫金額))"
		agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫履歴F.当月本部移動入庫金額)) + SUM(convert(money,G_在庫履歴F.当月移動入庫金額)) "
		agstrSQL = agstrSQL & " - SUM(convert(money,G_在庫履歴F.当月移動出庫金額))"
		agstrSQL = agstrSQL & " - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & "))"
		agstrSQL = agstrSQL & "  / (SUM(convert(money,G_在庫履歴F.前月末棚卸数)) + SUM(convert(money,G_在庫履歴F.当月仕入入庫数)) + SUM(convert(money,G_在庫履歴F.当月本部移動入庫数))"
		agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫履歴F.当月移動入庫数)) - SUM(convert(money,G_在庫履歴F.当月移動出庫数)) - SUM(convert(money,G_在庫履歴F.当月末棚卸数)))"
		agstrSQL = agstrSQL & " end end as 出庫単価"
		
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) as 売上出庫数,SUM(G_在庫履歴F.当月売上出庫数 * G_在庫履歴F." & apstrFieldNM & ") as 売上出庫金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月入力出庫数) as 出庫入力数,SUM(G_在庫履歴F.当月入力出庫数 * G_在庫履歴F." & apstrFieldNM & ") as 出庫入力金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) as 廃棄入力数,SUM((G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) * G_在庫履歴F." & apstrFieldNM & ") as 廃棄入力金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) as 出庫数計数"
		agstrSQL = agstrSQL & ",SUM((G_在庫履歴F.当月売上出庫数 + G_在庫履歴F.当月入力出庫数 + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) * G_在庫履歴F." & apstrFieldNM & ") as 出庫数計金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + SUM(G_在庫履歴F.当月棚卸出庫数) as 実棚出庫数"
		
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		agstrSQL = agstrSQL & " - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")  as 実棚出庫金額"
		
		'agstrSQL = agstrSQL & ",SUM((G_在庫履歴F.当月売上出庫数 + G_在庫履歴F.当月入力出庫数 + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数 + G_在庫履歴F.当月棚卸出庫数)  * G_在庫履歴F." & apstrFieldNM & ") as 実棚出庫金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月棚卸出庫数) as 出庫差異数"
		
		
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		agstrSQL = agstrSQL & " + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		agstrSQL = agstrSQL & " - SUM(((G_在庫履歴F.当月売上出庫数) + (G_在庫履歴F.当月入力出庫数)"
		agstrSQL = agstrSQL & " + (G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + (G_在庫履歴F.当月食材廃棄数))"
		agstrSQL = agstrSQL & " * G_在庫履歴F." & apstrFieldNM & ")"
		agstrSQL = agstrSQL & " - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ") as 出庫差異金額"
		
		'SUM(G_在庫履歴F.当月棚卸出庫数 * G_在庫履歴F." & apstrFieldNM & ")"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
		agstrSQL = agstrSQL & " from G_在庫履歴F "
		if agintKensakuJyouken = 1 then
			agstrSQL = agstrSQL & " left join M_部門 on "
			agstrSQL = agstrSQL & " G_在庫履歴F.企業CD = M_部門.企業CD "
			agstrSQL = agstrSQL & " and G_在庫履歴F.店舗CD = M_部門.店舗CD "
			agstrSQL = agstrSQL & " and G_在庫履歴F.部門CD = M_部門.部門CD "
		end if
		agstrSQL = agstrSQL & " left join VM_企業店舗食材 left join M_大分類 on "
		agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_大分類.企業CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		agstrSQL = agstrSQL & " left join M_中分類 on "
		agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_中分類.企業CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.中分類CD = M_中分類.中分類CD on "
		agstrSQL = agstrSQL & " G_在庫履歴F.企業CD = VM_企業店舗食材.企業CD "
		agstrSQL = agstrSQL & " and G_在庫履歴F.店舗CD = VM_企業店舗食材.店舗CD "
		agstrSQL = agstrSQL & " and G_在庫履歴F.企業食材CD = VM_企業店舗食材.企業食材CD "
		agstrSQL = agstrSQL & " left join M_店舗 on "
		agstrSQL = agstrSQL & " M_店舗.企業CD = G_在庫履歴F.企業CD "
		agstrSQL = agstrSQL & " and M_店舗.店舗CD = G_在庫履歴F.店舗CD "
		agstrSQL = agstrSQL & " WHERE M_店舗.店舗区分 = 0 "
		
		Select Case agstrProcID
		Case "0"	'通常機能
			agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & agintLogonKigyoCd
			agstrSQL = agstrSQL & " AND G_在庫履歴F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1"	'ｼﾞｰ機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "2"	'ｻﾞｰ機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"	'SVR機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		End Select
		
        '部門コード
        if aglngBumonCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD=" & aglngBumonCd
        else
			agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD >= 0"
        end if
        '大分類コード
        if aglngDaiBunruiCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
        end if
        '中分類コード
        if aglngTyuuBunruiCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
        end if
        '年月
        if agstrNengetu <> "" then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.年月='" & agstrNengetu & "' "
        end if
        
        'グループ集計--------------------------------
        agstrSQl = agstrSQL & " group by G_在庫履歴F.企業CD,VM_企業店舗食材.企業名称,G_在庫履歴F.店舗CD,M_店舗.店舗名称"
        if agintKensakuJyouken = 1 then
			agstrSQl = agstrSQL & ",G_在庫履歴F.部門CD,M_部門.部門名称"
        end if
        agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称,VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
        agstrSQl = agstrSQL & ",G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称,VM_企業店舗食材.新仕入先開始日"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位,VM_企業店舗食材.単価単位"
        '-------------------------------------------
        agstrSQl = agstrSQL & ") as TableAAA on"
        agstrSQl = agstrSQL & " TableAAA.単価単位 = M_単位.単位CD "
		agstrSQl = agstrSQL & " Where TableAAA.出庫数計金額<>0 and TableAAA.出庫差異金額<>0 "
      
		if agintKensakuJyouken = 0 then
			agstrSQL = agstrSQL & " order by 店舗CD,大分類CD,中分類CD,企業食材CD "
		else
			agstrSQL = agstrSQL & " order by 店舗CD,部門CD,大分類CD,中分類CD,企業食材CD "
		end if
        
    else
		
		if agintKeisanKbn = "0" then
			apstrFieldSnm = "前月末最終仕入単価"
		else
			apstrFieldSnm = "前月末月別総平均単価"
		end if
		
		'前月残数量
		apstrTouZan = "(G_在庫F.前月末棚卸数)+(G_在庫F.当月仕入入庫数)+(G_在庫F.当月本部移動入庫数)"
		apstrTouZan = apstrTouZan & "+ (G_在庫F.当月移動入庫数)-(G_在庫F.当月移動出庫数)-(G_在庫F.当月売上出庫数)"
		apstrTouZan = apstrTouZan & "-(G_在庫F.当月入力出庫数)-(G_在庫F.当月ﾒﾆｭｰ廃棄数)-(G_在庫F.当月食材廃棄数)"
		apstrTouZan = apstrTouZan & "-(G_在庫F.当月棚卸出庫数)"
		
		'翌月残数量
		apstrYokuZan = apstrTouZan & "+ (G_在庫F.翌月仕入入庫数)+(G_在庫F.翌月本部移動入庫数)"
		apstrYokuZan = apstrYokuZan & "+(G_在庫F.翌月移動入庫数)-(G_在庫F.翌月移動出庫数)-(G_在庫F.翌月売上出庫数)"
		apstrYokuZan = apstrYokuZan & "-(G_在庫F.翌月入力出庫数)-(G_在庫F.翌月ﾒﾆｭｰ廃棄数)-(G_在庫F.翌月食材廃棄数)"
		apstrYokuZan = apstrYokuZan & "-(G_在庫F.翌月棚卸出庫数)"
		
		agstrSQL = ""
		for aplngIdx = 0 to 1
			select case  agintNengetuFlg 
			case 1 '締年月の翌月指定時
				apstrFieldNM = "当月"
			case 2 '締年月の翌々月指定時
				apstrFieldNM = "翌月"
			case 3 '締年月未指定時
				if aplngIdx = 0 then
					apstrFieldNM = "当月"
					apstrYM = format(agstrNengetu,"yyyy/mm")
					agstrSQl = agstrSQL & " select 企業CD,企業名称,店舗CD,店舗名称,部門CD,部門名称"
					agstrSQl = agstrSQL & ",大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD,企業食材名称,単位名称"
					agstrSQl = agstrSQL & ",case when sum(convert(money,分子)) = 0 then 0 else case when sum(分母) = 0 then 0 else"
					agstrSQl = agstrSQL & " sum(convert(money,分子))/sum(分母) end end as 出庫単価 "
					agstrSQl = agstrSQL & ",SUM(売上出庫数) as 売上出庫数,Sum(出庫入力数) as 出庫入力数"
					agstrSQl = agstrSQL & ",SUM(出庫入力金額) as 出庫入力金額,Sum(売上出庫金額) as 売上出庫金額"
					agstrSQl = agstrSQL & ",Sum(廃棄入力数) as 廃棄入力数,Sum(廃棄入力金額) as 廃棄入力金額"
					agstrSQl = agstrSQL & ",SUM(出庫数計数) as 出庫数計数,Sum(出庫数計金額) as 出庫数計金額,Sum(実棚出庫数) as 実棚出庫数"
					agstrSQl = agstrSQL & ",SUM(実棚出庫金額) as 実棚出庫金額,Sum(出庫差異数) as 出庫差異数,Sum(出庫差異金額) as 出庫差異金額"
					agstrSQl = agstrSQL & " from ("
				else
					apstrFieldNM = "翌月"
					apstrYM = format(dateadd("m",-1,agstrNengetu),"yyyy/mm")
					agstrSQl = agstrSQl & " union "
				end if
			end select
			'データ取得
			agstrSQl = agstrSQL & "select TableAAA.*,M_単位.単位名称 from M_単位 right join "
			agstrSQL = agstrSQL & "(select"
			agstrSQL = agstrSQL & " '" & SESSION.SessionID & "' as SESSIONID"
			agstrSQL = agstrSQL & ",'" & agstrSysDate & "' as 作成日時"
			agstrSQL = agstrSQL & ",'" & agstrHeader & "' as 年月"
			agstrSQL = agstrSQL & ",G_在庫F.企業CD"
			agstrSQL = agstrSQL & ",G_在庫F.店舗CD,M_店舗.店舗名称"
			if agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & ",G_在庫F.部門CD,M_部門.部門名称"
			else
				agstrSQL = agstrSQL & ",0 as 部門CD,'aaa' as 部門名称"
			end if
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称 IS NULL THEN '未設定' ELSE M_大分類.大分類名称 END AS 大分類名称"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称 IS NULL THEN '未設定' ELSE M_中分類.中分類名称 END AS 中分類名称"
			agstrSQL = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称"
			
			select case agintNengetuFlg
			case 1		'当月
				agstrSQL = agstrSQL & ",CASE WHEN SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") + SUM(convert(money,G_在庫F.当月仕入入庫金額)) "
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月本部移動入庫金額)) + SUM(convert(money,G_在庫F.当月移動入庫金額)) - SUM(convert(money,G_在庫F.当月移動出庫金額)) "
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) "
				agstrSQL = agstrSQL & "= 0 THEN 0 "
				agstrSQL = agstrSQL & "ELSE CASE WHEN SUM(convert(money,G_在庫F.前月末棚卸数)) + SUM(convert(money,G_在庫F.当月仕入入庫数)) + SUM(convert(money,G_在庫F.当月本部移動入庫数))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月移動入庫数)) - SUM(convert(money,G_在庫F.当月移動出庫数)) - SUM(" & apstrTouZan & ")"
				agstrSQL = agstrSQL & " = 0 THEN 0 "
				agstrSQL = agstrSQL & "ELSE "
				agstrSQL = agstrSQL & " (SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") + SUM(convert(money,G_在庫F.当月仕入入庫金額)) "
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月本部移動入庫金額)) + SUM(convert(money,G_在庫F.当月移動入庫金額)) - SUM(convert(money,G_在庫F.当月移動出庫金額)) "
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)) "
				agstrSQL = agstrSQL & " / (SUM(convert(money,G_在庫F.前月末棚卸数)) + SUM(convert(money,G_在庫F.当月仕入入庫数)) + SUM(convert(money,G_在庫F.当月本部移動入庫数))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月移動入庫数)) - SUM(convert(money,G_在庫F.当月移動出庫数)) - SUM(" & apstrTouZan & ")) END END AS 出庫単価"				
			case 2		'翌月
				agstrSQL = agstrSQL & ",CASE WHEN SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月仕入入庫金額)) + SUM(convert(money,G_在庫F.翌月本部移動入庫金額))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫金額)) - SUM(convert(money,G_在庫F.翌月移動出庫金額))"
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				agstrSQL = agstrSQL & " = 0 THEN 0 "
				agstrSQL = agstrSQL & "ELSE CASE WHEN SUM(" & apstrTouZan & ") + SUM(convert(money,G_在庫F.翌月仕入入庫数)) + SUM(convert(money,G_在庫F.翌月本部移動入庫数))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫数)) - SUM(convert(money,G_在庫F.翌月移動出庫数)) - SUM(" & apstrYokuZan & ")"
				agstrSQL = agstrSQL & " = 0 THEN 0 "
				agstrSQL = agstrSQL & "ELSE (SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月仕入入庫金額)) + SUM(convert(money,G_在庫F.翌月本部移動入庫金額))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫金額)) - SUM(convert(money,G_在庫F.翌月移動出庫金額))"
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価))"
				agstrSQL = agstrSQL & " / (SUM(" & apstrTouZan & ") + SUM(convert(money,G_在庫F.翌月仕入入庫数)) + SUM(convert(money,G_在庫F.翌月本部移動入庫数))"
				agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫数)) - SUM(convert(money,G_在庫F.翌月移動出庫数)) - SUM(" & apstrYokuZan & "))"
				agstrSQL = agstrSQL & " END END as 出庫単価"
			case 3		'締年月なし
				if aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") + SUM(convert(money,G_在庫F.当月仕入入庫金額)) "
					agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月本部移動入庫金額)) + SUM(convert(money,G_在庫F.当月移動入庫金額)) - SUM(convert(money,G_在庫F.当月移動出庫金額)) "
					agstrSQL = agstrSQL & " - SUM(convert(money,G_在庫F.当月移動出庫金額)) - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) "
					agstrSQL = agstrSQL & " as 分子"
						 
					agstrSQL = agstrSQL & ",SUM(convert(money,G_在庫F.前月末棚卸数)) + SUM(convert(money,G_在庫F.当月仕入入庫数))"
					agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.当月移動入庫数)) - SUM(convert(money,G_在庫F.当月移動出庫数)) - SUM(" & apstrTouZan & ")"
					agstrSQL = agstrSQL & " as 分母"
					
				else					'翌月
					agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
					agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月仕入入庫金額)) + SUM(convert(money,G_在庫F.翌月本部移動入庫金額))"
					agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫金額)) - SUM(convert(money,G_在庫F.翌月移動出庫金額))"
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
					agstrSQL = agstrSQL & " as 分子"
					
					agstrSQL = agstrSQL & ",SUM(" & apstrTouZan & ") + SUM(convert(money,G_在庫F.翌月仕入入庫数)) + SUM(convert(money,G_在庫F.翌月本部移動入庫数))"
					agstrSQL = agstrSQL & " + SUM(convert(money,G_在庫F.翌月移動入庫数)) - SUM(convert(money,G_在庫F.翌月移動出庫数)) - SUM(" & apstrYokuZan & ")"
					agstrSQL = agstrSQL & " as 分母"
					
				end if
			end select
			
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) as 売上出庫数,SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) as 売上出庫金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫数) as 出庫入力数,SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) as 出庫入力金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) as 廃棄入力数,SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額) as 廃棄入力金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) as 出庫数計数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) + SUM(G_在庫F." & apstrFieldNM & "入力出庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額) as 出庫数計金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) + SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) as 実棚出庫数"
			
			'実棚出庫金額
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			case 2		'翌月
				agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			case 3		'締年月なし
				if aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				else					'翌月
					agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				end if				
			end select
			
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) "
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
			case 2		'翌月
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			case 3		'締年月なし
				if aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
				else					'翌月
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				end if				
			end select
			agstrSQL = agstrSQL & " as 実棚出庫金額"
			

			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) as 出庫差異数"
			
			
			'出庫差異金額
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			case 2		'翌月
				agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			case 3		'締年月なし
				if aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				else					'翌月
					agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				end if				
			end select
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) -  SUM(G_在庫F." & apstrFieldNM & "売上出庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) -  SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額)"
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
			case 2		'翌月
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			case 3		'締年月なし
				if aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
				else					'翌月
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				end if				
			end select
			agstrSQL = agstrSQL & " as 出庫差異金額"
					
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
			agstrSQL = agstrSQL & " from G_在庫F "
			if agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & " left join M_部門 on "
				agstrSQL = agstrSQL & " G_在庫F.企業CD = M_部門.企業CD "
				agstrSQL = agstrSQL & " and G_在庫F.店舗CD = M_部門.店舗CD "
				agstrSQL = agstrSQL & " and G_在庫F.部門CD = M_部門.部門CD "
			end if
			agstrSQL = agstrSQL & " left join VM_企業店舗食材 left join M_大分類 on "
			agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_大分類.企業CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			agstrSQL = agstrSQL & " left join M_中分類 on "
			agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_中分類.企業CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.中分類CD = M_中分類.中分類CD on "
			agstrSQL = agstrSQL & " G_在庫F.企業CD = VM_企業店舗食材.企業CD "
			agstrSQL = agstrSQL & " and G_在庫F.店舗CD = VM_企業店舗食材.店舗CD "
			agstrSQL = agstrSQL & " and G_在庫F.企業食材CD = VM_企業店舗食材.企業食材CD "
			agstrSQL = agstrSQL & " left join M_店舗 on "
			agstrSQL = agstrSQL & " M_店舗.企業CD = G_在庫F.企業CD "
			agstrSQL = agstrSQL & " and M_店舗.店舗CD = G_在庫F.店舗CD "
			agstrSQL = agstrSQL & " WHERE M_店舗.店舗区分 = 0 "
			
			Select Case agstrProcID
			Case "0"	'通常機能
				agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & agintLogonKigyoCd
				agstrSQL = agstrSQL & " AND G_在庫F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
			Case "1"	'ｼﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "2"	'ｻﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "3"	'SVR機能
				agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				agstrSQL = agstrSQL & " AND right('000000'+convert(varchar,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			End Select
			
			'部門コード
			if aglngBumonCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND G_在庫F.部門CD=" & aglngBumonCd
			else
				agstrSQL = agstrSQL & " AND G_在庫F.部門CD >= 0"
			end if
			'大分類コード
			if aglngDaiBunruiCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
			end if
			'中分類コード
			if aglngTyuuBunruiCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
			end if
			'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合
			if agintNengetuFlg = 3 then
				agstrSQL = agstrSQL & " AND G_在庫F.年月 = '" & apstrYM & "'"
			end if
			'グループ集計--------------------------------
			agstrSQl = agstrSQL & " group by G_在庫F.企業CD,VM_企業店舗食材.企業名称,G_在庫F.店舗CD,M_店舗.店舗名称"
			if agintKensakuJyouken = 1 then
				agstrSQl = agstrSQL & ",G_在庫F.部門CD,M_部門.部門名称"
			end if
			agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称,VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
			agstrSQl = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称,VM_企業店舗食材.新仕入先開始日"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位,VM_企業店舗食材.単価単位"
			'-------------------------------------------
			agstrSQl = agstrSQL & ") as TableAAA on"
			agstrSQl = agstrSQL & " TableAAA.単価単位 = M_単位.単位CD "
			agstrSQl = agstrSQL & " Where TableAAA.出庫数計金額<>0 and TableAAA.出庫差異金額<>0 "
			if agintNengetuFlg <> 3 then
				exit for
			else
				if aplngIdx = 1 then
					agstrSQl = agstrSQL & " ) as Tablebbb "
					'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合のグループ集計--------------------------------
					agstrSQl = agstrSQL & " group by 企業CD,店舗CD,店舗名称,企業名称"
					agstrSQl = agstrSQL & ",部門CD,部門名称,大分類CD,大分類名称,中分類CD,中分類名称"
					agstrSQl = agstrSQL & ",企業食材CD,企業食材名称,単位名称"
					'-------------------------------------------
				end if
			end if
	    next
	    if agintKensakuJyouken = 0 then
			agstrSQL = agstrSQL & " order by 店舗CD,大分類CD,中分類CD,企業食材CD "
		else
			agstrSQL = agstrSQL & " order by 店舗CD,部門CD,大分類CD,中分類CD,企業食材CD "
		end if
    end if

    afCrtSQL = agstrSQL
	
end function

Function afCreateWkData()
'************************************************************************
'*  関数名　　: Function afCreateWkData() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/20 Ver 001 版数を001とする by oisi
'************************************************************************
	Dim xSql
	Dim xCnt
	
	On Error Resume Next
	
	afCreateWkData = False
		
	'SQL文作成
	xSql = xSql & "INSERT INTO SVG_食材ロス一覧"
	xSql = xSql & "("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",年月"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",出庫単価"
	xSql = xSql & ",売上出庫数"
	xSql = xSql & ",売上出庫金額"
	xSql = xSql & ",入力出庫数"
	xSql = xSql & ",入力出庫金額"
	xSql = xSql & ",廃棄出庫数"
	xSql = xSql & ",廃棄出庫金額"
	xSql = xSql & ",出庫数計数"
	xSql = xSql & ",出庫数計金額"
	xSql = xSql & ",実棚出庫数"
	xSql = xSql & ",実棚出庫金額"
	xSql = xSql & ",出庫差異数"
	xSql = xSql & ",出庫差異金額"
	xSql = xSql & ",単価単位"
	xSql = xSql & ",単位名称"
	xSql = xSql & ")"
	xSql = xSql & agstrSQL
	
	objConn.execute xSql,xCnt
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'カウンター
	agintCnt = agintCnt + xCnt
	
	afCreateWkData = True
	
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: 2010/03/23 Rev10.4.16 SVF対応 by oisi
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
    afUpdateWorkDataDisplayName = False
    
	'帳票表示設定を取得
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVG_食材ロス一覧", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVG_食材ロス一覧"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVG_食材ロス一覧"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	If CInt(apintError) <> SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
	End If
	
	'エラー分別
	select case apintError
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "在庫関連にデータの不備がありました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	Case SQL_DATA_NONE
		apstrMsg = "検索データがありませんでした"
	Case SQL_NG
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	Case Else
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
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