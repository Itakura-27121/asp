<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : 
'*  更新履歴    : Rev 13.7.12 アイビー向け開発のためggr170より分割し作成 by 江崎
'*              : Rev 14.5.23 金額計算参照項目見直し  by 樋野
'*              : Rev 15.3.6  ゼロ除算が発生する場合があるバグ修正 by 鈴木
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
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
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->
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
	parent.fraCommand.imgPreview.src="../images/preview.gIf";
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
	Dim agstrSql
    Dim aglngKigyoCd                        '企業コード
    Dim agintKensakuJyouken                 '検索条件
    Dim aglngTenpoCd                        '店舗コード
    Dim aglngBumonCd                        '部門コード
    Dim aglngDaiBunruiCd                    '大分類コード
    Dim aglngTyuuBunruiCd                   '中分類コード
    Dim agstrNengetu						'検索年月度
    Dim agstrShime							'在庫締年月
    Dim agintKeisanKbn						'単価計算区分
    Dim agintKeisanKbn_Hanseihin			'単価計算区分_半製品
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
    
	Call asMain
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
    If aglngDaiBunruiCd = "" Then
        aglngDaiBunruiCd = "NOSELECT"
    End If    
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    If aglngTyuuBunruiCd = "" Then
        aglngTyuuBunruiCd = "NOSELECT"
    End If
    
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
    
End Sub

Function afGetMatubi()
'************************************************************************
'*  関数名　　: Function afGetMatubi() 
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
	
	Call csGetGetudoDate(agstrNengetu,agstrShimeni,agintGetudoFlg,Temp,agstrGetumatu)
	
	If agstrGetumatu = "" Then
		Call csOutputLogTxt(err.number, "afGetMatubi(crw.asp):" & err.Description , "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		exit Function
	End If
	
	agstrHeader = left(agstrNengetu,4) & "年" & right(agstrNengetu,2) & "月度"
	agstrHeader = agstrHeader & " (" & format(Temp,"yyyy年mm月dd日") & " ～ " & format(agstrGetumatu,"yyyy年mm月dd日") & ")"
	
	afGetMatubi = true
	
End Function

Function afGetTanka()
'************************************************************************
'*  関数名　　: Function afGetTanka() 
'*  機能概要　: 在庫単価計算区分取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'************************************************************************
	Dim xSql
	
	afGetTanka = false
	
	xSql = "SELECT "
	xSql = xSql & " 単価計算区分"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd

	Select Case cfGetSearchData(xSql, agintKeisanKbn, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTanka(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
	
	xSql = "SELECT "
	xSql = xSql & " 単価計算区分_半製品"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd

	Select Case cfGetSearchData(xSql, agintKeisanKbn_Hanseihin, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTanka(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
	
	
	afGetTanka = true
End Function

Function afChkExist()
'************************************************************************
'*  関数名　　: Function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrResutl     '戻り値            
	Dim apintFlg		'在庫or在庫履歴判断用フラグ
	Dim apTemp()
	
    afChkExist = false  
	
	apintFlg = 1		'デフォルト(在庫F指定)
	agintNengetuFlg = 0
	
	'単価計算区分取得
	If afGetTanka() = false Then Exit Function
	
	If agstrMZaikoFlg = 0 Then
		If format(agstrShime,"yyyy/mm") >= agstrNengetu Then
			apintFlg = 0				'在庫履歴指定
		End If
		If format(dateadd("m",1,agstrShime),"yyyy/mm") = agstrNengetu Then
			agintNengetuFlg = 1			'当月(在庫F指定)
		Else
			agintNengetuFlg = 2			'翌月(在庫F指定)
		End If
	Else
		agintNengetuFlg = 3			'入力月の当月＆入力月-1の翌月(在庫F指定)
	End If
	
	'SQL文作成（グローバルにセット）
	agstrSql = ""
	If agintKeisanKbn = "0" And agintKeisanKbn_Hanseihin = "2" Then
		'通常食材と半製品で単価計算区分を変更
		'①通常食材
		agstrSql = agstrSql & afCrtSQL(apintFlg, agintKeisanKbn, "0")
		'②半製品
		agstrSql = agstrSql & " UNION ALL "
		agstrSql = agstrSql & afCrtSQL(apintFlg, "2", "1")
	Else
		'通常食材と半製品で単価計算区分は同一
		agstrSql = agstrSql & afCrtSQL(apintFlg, agintKeisanKbn, "")
	End If
	'ORDER BY句
	If agintKensakuJyouken = 0 Then
		agstrSql = agstrSql & " ORDER BY 店舗CD"
		agstrSql = agstrSql & "         ,大分類CD"
		agstrSql = agstrSql & "         ,中分類CD"
		agstrSql = agstrSql & "         ,企業食材CD "
	Else
		agstrSql = agstrSql & " ORDER BY 店舗CD"
		agstrSql = agstrSql & "         ,部門CD"
		agstrSql = agstrSql & "         ,大分類CD"
		agstrSql = agstrSql & "         ,中分類CD"
		agstrSql = agstrSql & "         ,企業食材CD "
	End If
	
    Select Case cfMkArraySearchData(agstrSql, apstrResutl, apTemp, False)
    case SQL_SUCCESS
        If apstrResutl = 0 Then
            Exit Function
        End If
    Case SQL_DATA_NONE
        exit Function
    Case SQL_NG
		Call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
        Exit Function
    End Select
    
    afChkExist = true
    
End Function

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
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xTemp
	Dim xRetValue
	
	xSql = "SELECT *"
	xSql = xSql & "," & agintKensakuJyouken & " AS 検索条件"
	xSql = xSql & " FROM SVG_食材ロス一覧"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'" 
	xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"

	xRetValue = cfGetSearchData(xSql,xTemp,True)
	'データが取得できない場合、処理を抜ける
	If xRetValue <> SQL_SUCCESS Then
		Call asErrorHTML(xRetValue)
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tgr170.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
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
	
	If bRunSuccess Then ' 成功
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()

end sub

Function afCrtSQL(apintFlg, vintKeisanKbn, vstrHanseihinKbn)
'************************************************************************
'*  関数名      : Function afCrtSQL() 
'*  機能概要    : SQL文の作成
'*  引数        : apintFlg:0=存在チェック,1=データ取得
'*  戻り値      : 無し
'*  備考        :
'************************************************************************
    Dim xSql
    Dim aplngIdx            'ループカウンタ
    Dim apblnWork           'ワーク 
    Dim apstrFieldNM
    Dim apstrFieldSnm
    Dim apstrFieldTnm
    Dim apstrYM
    Dim apstrTouZan
    Dim apstrYokuZan
    
    If apintFlg = 0 Then
		If vintKeisanKbn = "0" Then
			apstrFieldNM = "当月末最終仕入出庫単価"
			apstrFieldSnm = "前月末最終仕入単価"
			apstrFieldTnm = "当月末最終仕入単価"
		Else
			apstrFieldNM = "当月末月別総平均単価"
			apstrFieldSnm = "前月末月別総平均単価"
			apstrFieldTnm = "当月末月別総平均単価"
		End If
		'存在チェック
		xSql = "SELECT TableAAA.*"
		xSql = xSql & ",M_単位.単位名称 FROM M_単位 RIGHT JOIN "
		xSql = xSql & "(SELECT "
		xSql = xSql & "        '" & SESSION.SessionID & "' AS SESSIONID"
		xSql = xSql & "        ,'" & agstrSysDate & "' AS 作成日時"
		xSql = xSql & "        ,'" & agstrHeader & "' AS 年月"
		xSql = xSql & "        ,G_在庫履歴F.企業CD"
		xSql = xSql & "        ,G_在庫履歴F.店舗CD,M_店舗.店舗名称"

		If agintKensakuJyouken = 1 Then
			xSql = xSql & "        ,G_在庫履歴F.部門CD,M_部門.部門名称"
		Else
			xSql = xSql & "        ,0 as 部門CD,'aaa' AS 部門名称"
		End If

		xSql = xSql & "        ,CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
		xSql = xSql & "        ,CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
		xSql = xSql & "        ,CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
		xSql = xSql & "        ,CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
		xSql = xSql & "        ,G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称"
		
		xSql = xSql & "        ,CASE WHEN (  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		xSql = xSql & "                    + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		xSql = xSql & "                    + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		xSql = xSql & "                    + SUM(G_在庫履歴F.当月生産入庫金額)"
		xSql = xSql & "                    - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")) = 0 THEN 0 "
		xSql = xSql & "              ELSE CASE WHEN SUM(   G_在庫履歴F.前月末棚卸数 + G_在庫履歴F.当月仕入入庫数 + G_在庫履歴F.当月本部移動入庫数"
		xSql = xSql & "                        + G_在庫履歴F.当月移動入庫数 - G_在庫履歴F.当月移動出庫数 - G_在庫履歴F.当月末棚卸数) = 0 THEN 0"
		xSql = xSql & "                    ELSE"
		xSql = xSql & "                         (  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ") + SUM(CONVERT(money,G_在庫履歴F.当月仕入入庫金額))"
		xSql = xSql & "                          + SUM(CONVERT(money,G_在庫履歴F.当月本部移動入庫金額)) + SUM(CONVERT(money,G_在庫履歴F.当月移動入庫金額)) "
		xSql = xSql & "                          - SUM(CONVERT(money,G_在庫履歴F.当月移動出庫金額))"
		xSql = xSql & "                          + SUM(G_在庫履歴F.当月生産入庫金額)"
		xSql = xSql & "                          - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & "))"
		xSql = xSql & "                          / (SUM(CONVERT(money,G_在庫履歴F.前月末棚卸数)) + SUM(CONVERT(money,G_在庫履歴F.当月仕入入庫数)) + SUM(CONVERT(money,G_在庫履歴F.当月本部移動入庫数))"
		xSql = xSql & "                          + SUM(CONVERT(money,G_在庫履歴F.当月移動入庫数)) - SUM(CONVERT(money,G_在庫履歴F.当月移動出庫数)) - SUM(CONVERT(money,G_在庫履歴F.当月末棚卸数)))"
		xSql = xSql & "              END"
		xSql = xSql & "         END AS 出庫単価"
		
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月売上出庫数) AS 売上出庫数"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月売上出庫金額) AS 売上出庫金額"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月入力出庫数) AS 出庫入力数"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月入力出庫金額) AS 出庫入力金額"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) AS 廃棄入力数"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月食材廃棄金額 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄金額 ) AS 廃棄入力金額"
		xSql = xSql & "        ,  SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) "
		xSql = xSql & "         + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + SUM(G_在庫履歴F.当月生産出庫数) AS 出庫数計数"
		xSql = xSql & "        ,SUM(  G_在庫履歴F.当月売上出庫金額 + G_在庫履歴F.当月入力出庫金額 "
		xSql = xSql & "              + G_在庫履歴F.当月食材廃棄金額 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄金額 + G_在庫履歴F.当月生産出庫金額) AS 出庫数計金額"
		xSql = xSql & "        ,  SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) "
		xSql = xSql & "         + SUM(G_在庫履歴F.当月棚卸出庫数) + SUM(G_在庫履歴F.当月生産出庫数) AS 実棚出庫数"
		xSql = xSql & "        ,  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		xSql = xSql & "         + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		xSql = xSql & "         + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		xSql = xSql & "         - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")  AS 実棚出庫金額"
		'出庫差異数の考え方を変更!!
		xSql = xSql & "        ,CASE WHEN CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) = 1 THEN"
		xSql = xSql & "         SUM(G_在庫履歴F.当月棚卸出庫数 + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数)"
		xSql = xSql & "         ELSE SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数)"
		xSql = xSql & "         END AS 出庫差異数"
		'出庫差異数の考え方を変更!!
		xSql = xSql & "         , SUM(G_在庫履歴F.当月棚卸出庫金額) AS 出庫差異金額 "
		'半製品の場合を考慮
		xSql = xSql & "         ,CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
		xSql = xSql & "          CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"

		xSql = xSql & "        ,SUM(G_在庫履歴F.当月生産出庫数) AS 生産出庫数"
		xSql = xSql & "        ,SUM(G_在庫履歴F.当月生産出庫金額) AS 生産出庫金額"
		xSql = xSql & "        ,CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) AS ﾛｽ管理対象区分"

		xSql = xSql & "   FROM G_在庫履歴F "

		If agintKensakuJyouken = 1 Then
			xSql = xSql & " LEFT JOIN M_部門 ON "
			xSql = xSql & "               G_在庫履歴F.企業CD = M_部門.企業CD "
			xSql = xSql & "           AND G_在庫履歴F.店舗CD = M_部門.店舗CD "
			xSql = xSql & "           AND G_在庫履歴F.部門CD = M_部門.部門CD "
		End If

		xSql = xSql & " LEFT JOIN VM_企業店舗食材 "
		xSql = xSql & " LEFT JOIN M_大分類 ON "
		xSql = xSql & "               VM_企業店舗食材.企業CD = M_大分類.企業CD "
		xSql = xSql & "           AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		xSql = xSql & " LEFT JOIN M_中分類 ON "
		xSql = xSql & "               VM_企業店舗食材.企業CD = M_中分類.企業CD "
		xSql = xSql & "           AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
		xSql = xSql & "           AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON"
		xSql = xSql & "               G_在庫履歴F.企業CD = VM_企業店舗食材.企業CD "
		xSql = xSql & "           AND G_在庫履歴F.店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & "           AND G_在庫履歴F.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_店舗 ON "
		xSql = xSql & "               M_店舗.企業CD = G_在庫履歴F.企業CD "
		xSql = xSql & "           AND M_店舗.店舗CD = G_在庫履歴F.店舗CD "

		xSql = xSql & " LEFT JOIN M_企業食材 ON "
		xSql = xSql & "           M_企業食材.企業CD     = G_在庫履歴F.企業CD "
		xSql = xSql & "       AND M_企業食材.企業食材CD = G_在庫履歴F.企業食材CD "

		xSql = xSql & " WHERE "
		
		Select Case agstrProcID
		Case "0"	'通常機能
			xSql = xSql & "     G_在庫履歴F.企業CD = " & agintLogonKigyoCd
			xSql = xSql & " AND G_在庫履歴F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1"	'ｼﾞｰ機能
			xSql = xSql & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			xSql = xSql & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				xSql = xSql & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		Case "2"	'ｻﾞｰ機能
			xSql = xSql & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			xSql = xSql & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				xSql = xSql & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		Case "3"	'SVR機能
			xSql = xSql & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			xSql = xSql & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				xSql = xSql & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		End Select
		
        '部門コード
        If aglngBumonCd <> "NOSELECT" Then
            xSql = xSql & " AND G_在庫履歴F.部門CD=" & aglngBumonCd
        Else
			xSql = xSql & " AND G_在庫履歴F.部門CD >= 0"
        End If
        '大分類コード
        If aglngDaiBunruiCd <> "NOSELECT" Then
            xSql = xSql & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
        End If
        '中分類コード
        If aglngTyuuBunruiCd <> "NOSELECT" Then
            xSql = xSql & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
        End If
        '年月
        If agstrNengetu <> "" Then
            xSql = xSql & " AND G_在庫履歴F.年月='" & agstrNengetu & "' "
        End If
        
		If vstrHanseihinKbn <> "" Then
			xSql = xSql & " AND VM_企業店舗食材.半製品区分 = " & vstrHanseihinKbn
		End If
		
        'グループ集計--------------------------------
        xSql = xSql & " GROUP BY G_在庫履歴F.企業CD"
        xSql = xSql & "         ,VM_企業店舗食材.企業名称"
        xSql = xSql & "         ,G_在庫履歴F.店舗CD"
        xSql = xSql & "         ,M_店舗.店舗名称"

        If agintKensakuJyouken = 1 Then
			xSql = xSql & ",G_在庫履歴F.部門CD"
			xSql = xSql & ",M_部門.部門名称"
        End If

        xSql = xSql & ",VM_企業店舗食材.大分類CD"
        xSql = xSql & ",M_大分類.大分類名称"
        xSql = xSql & ",VM_企業店舗食材.中分類CD"
        xSql = xSql & ",M_中分類.中分類名称"
        xSql = xSql & ",G_在庫履歴F.企業食材CD"
        xSql = xSql & ",VM_企業店舗食材.企業食材名称"
        xSql = xSql & ",VM_企業店舗食材.新仕入先開始日"
        xSql = xSql & ",VM_企業店舗食材.新単価単位"
        xSql = xSql & ",VM_企業店舗食材.単価単位"
        xSql = xSql & ",VM_企業店舗食材.半製品区分"
        xSql = xSql & ",M_企業食材.本部在庫単位"
        '-------------------------------------------

        xSql = xSql & ") AS TableAAA ON"
        xSql = xSql & " TableAAA.単価単位 = M_単位.単位CD "

		'棚ロスありきの考えを変更
		xSql = xSql & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄入力金額 <> 0) "
        xSql = xSql & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "
        
    Else
		
		If agintKeisanKbn = "0" Then
			apstrFieldSnm = "前月末最終仕入単価"
		Else
			apstrFieldSnm = "前月末月別総平均単価"
		End If
		
		'前月残数量
		apstrTouZan = "(G_在庫F.前月末棚卸数)+(G_在庫F.当月仕入入庫数)+(G_在庫F.当月本部移動入庫数)"
		apstrTouZan = apstrTouZan & "+ (G_在庫F.当月移動入庫数)+ (G_在庫F.当月生産入庫数)-(G_在庫F.当月移動出庫数)-(G_在庫F.当月売上出庫数)"
		apstrTouZan = apstrTouZan & "-(G_在庫F.当月入力出庫数)-(G_在庫F.当月ﾒﾆｭｰ廃棄数)-(G_在庫F.当月食材廃棄数)"
		apstrTouZan = apstrTouZan & "-(G_在庫F.当月棚卸出庫数)-(G_在庫F.当月生産出庫数)"
		
		'翌月残数量
		apstrYokuZan = apstrTouZan & "+ (G_在庫F.翌月仕入入庫数)+(G_在庫F.翌月本部移動入庫数)"
		apstrYokuZan = apstrYokuZan & "+(G_在庫F.翌月移動入庫数)+(G_在庫F.翌月生産入庫数)-(G_在庫F.翌月移動出庫数)-(G_在庫F.翌月売上出庫数)"
		apstrYokuZan = apstrYokuZan & "-(G_在庫F.翌月入力出庫数)-(G_在庫F.翌月ﾒﾆｭｰ廃棄数)-(G_在庫F.翌月食材廃棄数)"
		apstrYokuZan = apstrYokuZan & "-(G_在庫F.翌月棚卸出庫数)-(G_在庫F.翌月生産出庫数)"
		
		xSql = ""
		For aplngIdx = 0 To 1
			Select Case  agintNengetuFlg 
			Case 1 '締年月の翌月指定時
				apstrFieldNM = "当月"
			Case 2 '締年月の翌々月指定時
				apstrFieldNM = "翌月"
			Case 3 '締年月未指定時
				If aplngIdx = 0 Then
					apstrFieldNM = "当月"
					apstrYM = format(agstrNengetu,"yyyy/mm")

					xSql = xSql & " SELECT "
					xSql = xSql & "        MAX(SESSIONID)"
					xSql = xSql & "       ,MAX(作成日時)"
					xSql = xSql & "       ,MAX(年月)"
					xSql = xSql & "       ,企業CD"
					xSql = xSql & "       ,店舗CD"
					xSql = xSql & "       ,店舗名称"
					xSql = xSql & "       ,部門CD"
					xSql = xSql & "       ,部門名称"
					xSql = xSql & "       ,大分類CD"
					xSql = xSql & "       ,大分類名称"
					xSql = xSql & "       ,中分類CD"
					xSql = xSql & "       ,中分類名称"
					xSql = xSql & "       ,企業食材CD"
					xSql = xSql & "       ,企業食材名称"
					xSql = xSql & "       ,CASE WHEN SUM(CONVERT(money,分子)) = 0 THEN 0 "
					xSql = xSql & "             ELSE "
					xSql = xSql & "                  CASE WHEN SUM(分母) = 0 THEN SUM(最終仕入単価) "
					xSql = xSql & "                       ELSE SUM(CONVERT(money,分子)) / SUM(分母) "
					xSql = xSql & "                  END "
					xSql = xSql & "        END AS 出庫単価 "
					xSql = xSql & "       ,SUM(売上出庫数)   AS 売上出庫数"
					xSql = xSql & "       ,SUM(売上出庫金額) AS 売上出庫金額"
					xSql = xSql & "       ,SUM(出庫入力数)   AS 出庫入力数"
					xSql = xSql & "       ,SUM(出庫入力金額) AS 出庫入力金額"
					xSql = xSql & "       ,SUM(廃棄入力数)   AS 廃棄入力数"
					xSql = xSql & "       ,SUM(廃棄入力金額) AS 廃棄入力金額"
					xSql = xSql & "       ,SUM(出庫数計数)   AS 出庫数計数"
					xSql = xSql & "       ,SUM(出庫数計金額) AS 出庫数計金額"
					xSql = xSql & "       ,SUM(実棚出庫数)   AS 実棚出庫数"
					xSql = xSql & "       ,SUM(実棚出庫金額) AS 実棚出庫金額"
					xSql = xSql & "       ,SUM(出庫差異数)   AS 出庫差異数"
					xSql = xSql & "       ,SUM(出庫差異金額) AS 出庫差異金額"
					xSql = xSql & "       ,MAX(単価単位)"
					xSql = xSql & "       ,SUM(生産出庫数)   AS 生産出庫数"
					xSql = xSql & "       ,SUM(生産出庫金額) AS 生産出庫金額"
					xSql = xSql & "       ,MAX(ﾛｽ管理対象区分) AS ﾛｽ管理対象区分"
					xSql = xSql & "       ,MAX(単位名称) AS 単位名称"
					xSql = xSql & " FROM ("
				Else
					apstrFieldNM = "翌月"
					apstrYM = format(dateadd("m",-1,agstrNengetu),"yyyy/mm")
					xSql = xSql & " UNION "
				End If
			End Select

			'データ取得
			xSql = xSql & "SELECT TableAAA.*"
			xSql = xSql & "      ,M_単位.単位名称 FROM M_単位 RIGHT JOIN "
			xSql = xSql & "      (SELECT"
			xSql = xSql & "              '" & SESSION.SessionID & "' as SESSIONID"
			xSql = xSql & "             ,'" & agstrSysDate & "' as 作成日時"
			xSql = xSql & "             ,'" & agstrHeader & "' as 年月"
			xSql = xSql & "             ,G_在庫F.企業CD"
			xSql = xSql & "             ,G_在庫F.店舗CD,M_店舗.店舗名称"

			If agintKensakuJyouken = 1 Then
				xSql = xSql & ",G_在庫F.部門CD"
				xSql = xSql & ",M_部門.部門名称"
			Else
				xSql = xSql & ",0 AS 部門CD"
				xSql = xSql & ",'aaa' AS 部門名称"
			End If
			
			xSql = xSql & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
			xSql = xSql & ",CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
			xSql = xSql & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
			xSql = xSql & ",CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
			xSql = xSql & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称"
			
			Select Case agintNengetuFlg
			Case 1		'当月
				xSql = xSql & ",CASE WHEN   SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
				xSql = xSql & "           - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		        xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
				xSql = xSql & "           - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) = 0 THEN 0 "
				xSql = xSql & "      ELSE "
				xSql = xSql & "           CASE WHEN   SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.当月仕入入庫数)) "
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.当月本部移動入庫数))"
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
				xSql = xSql & "                     - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
				xSql = xSql & "                     - SUM(" & apstrTouZan & ") = 0 THEN SUM(G_在庫F.当月末最終仕入単価) "
				xSql = xSql & "                ELSE "
				xSql = xSql & "                      (  SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
				xSql = xSql & "                       + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
				xSql = xSql & "                       + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
				xSql = xSql & "                       + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
				xSql = xSql & "                       - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		        xSql = xSql & "                       + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
				xSql = xSql & "                       - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				xSql = xSql & "                      ) "
				xSql = xSql & "                      / (  SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
				xSql = xSql & "                         + SUM(CONVERT(money,G_在庫F.当月仕入入庫数)) "
				xSql = xSql & "                         + SUM(CONVERT(money,G_在庫F.当月本部移動入庫数))"
				xSql = xSql & "                         + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
				xSql = xSql & "                         - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
				xSql = xSql & "                         - SUM(" & apstrTouZan & ")"
				xSql = xSql & "                        ) "
				xSql = xSql & "           END "
				xSql = xSql & " END AS 出庫単価"				
			Case 2		'翌月
				xSql = xSql & ",CASE WHEN   SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
				xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
				xSql = xSql & "           - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		        xSql = xSql & "           + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
				xSql = xSql & "           - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価) = 0 THEN 0 "
				xSql = xSql & " ELSE "
				xSql = xSql & "           CASE WHEN   SUM(" & apstrTouZan & ") "
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
				xSql = xSql & "                     + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
				xSql = xSql & "                     - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
				xSql = xSql & "                     - SUM(" & apstrYokuZan & ") = 0 THEN SUM(G_在庫F.翌月末最終仕入単価) "
				xSql = xSql & "                ELSE (  SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				xSql = xSql & "                      + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
				xSql = xSql & "                      + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
				xSql = xSql & "                      + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
				xSql = xSql & "                      - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		        xSql = xSql & "                      + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
				xSql = xSql & "                      - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				xSql = xSql & "                     )"
				xSql = xSql & "                     / (  SUM(" & apstrTouZan & ") "
				xSql = xSql & "                        + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
				xSql = xSql & "                        + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
				xSql = xSql & "                        + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
				xSql = xSql & "                        - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
				xSql = xSql & "                        - SUM(" & apstrYokuZan & ")"
				xSql = xSql & "                       ) "
				xSql = xSql & "      END "
				xSql = xSql & " END AS 出庫単価"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & ",  SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
					xSql = xSql & " - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		            xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
					xSql = xSql & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) "
					xSql = xSql & " AS 分子"
						 
					xSql = xSql & ",  SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月仕入入庫数))"
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
					xSql = xSql & " - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
					xSql = xSql & " - SUM(" & apstrTouZan & ")"
					xSql = xSql & " AS 分母"
					
				Else					'翌月
					xSql = xSql & ",  SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
					xSql = xSql & " - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		            xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
					xSql = xSql & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
					xSql = xSql & " AS 分子"
					
					xSql = xSql & ",  SUM(" & apstrTouZan & ") "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
					xSql = xSql & " + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
					xSql = xSql & " - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
					xSql = xSql & " - SUM(" & apstrYokuZan & ")"
					xSql = xSql & " AS 分母"
					
				End If
                '当月末最終仕入出庫単価の計算式で分母が0の場合にこちらの単価を表示
			    select case agintNengetuFlg
			    case 1		'当月			
				    xSql = xSql & ",SUM(G_在庫F.当月末最終仕入単価)" 
			    case 2		'翌月
				    xSql = xSql & ",SUM(G_在庫F.翌月末最終仕入単価)"
			    case 3		'締年月なし
				    If aplngIdx = 0 Then	'当月
					    xSql = xSql & ",SUM(G_在庫F.当月末最終仕入単価)" 
				    Else					'翌月
					    xSql = xSql & ",SUM(G_在庫F.翌月末最終仕入単価)"
				    End If				
			    end select
			    xSql = xSql & " AS 最終仕入単価"
			End Select
			
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数)   AS 売上出庫数"
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) AS 売上出庫金額"
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫数)   AS 出庫入力数"
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) AS 出庫入力金額"
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)            AS 廃棄入力数"
			xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)   AS 廃棄入力金額"
			xSql = xSql & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫数) AS 出庫数計数"
			xSql = xSql & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) + SUM(G_在庫F." & apstrFieldNM & "入力出庫金額)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫金額) AS 出庫数計金額"
			xSql = xSql & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) "
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫数) + SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 実棚出庫数"
			
			'実棚出庫金額
			select case agintNengetuFlg
			case 1		'当月			
				xSql = xSql & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			case 2		'翌月
				xSql = xSql & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				Else					'翌月
					xSql = xSql & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				End If				
			end select
			
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) "
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			xSql = xSql & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) "
			select case agintNengetuFlg
			case 1		'当月			
				xSql = xSql & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
			case 2		'翌月
				xSql = xSql & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
				Else					'翌月
					xSql = xSql & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				End If				
			end select
			xSql = xSql & " AS 実棚出庫金額"
			'出庫差異の考え方を変更!!
			'xSql = xSql & ",SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 出庫差異数"
			xSql = xSql & ",CASE WHEN CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) = 1 THEN"
			xSql = xSql & " SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数 + G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			xSql = xSql & " ELSE SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			xSql = xSql & " END AS 出庫差異数"
			
			'出庫差異金額
			Select Case agintNengetuFlg
			Case 1		'当月			
				xSql = xSql & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			Case 2		'翌月
				xSql = xSql & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				Else					'翌月
					xSql = xSql & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				End If				
			End Select

			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) "
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			xSql = xSql & " + SUM(G_在庫F." & apstrFieldNM & "生産入庫金額)"
			xSql = xSql & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) "
			xSql = xSql & " - SUM(G_在庫F." & apstrFieldNM & "売上出庫金額)"
			xSql = xSql & " - SUM(G_在庫F." & apstrFieldNM & "生産出庫金額) "
			xSql = xSql & " - SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) "

			Select Case agintNengetuFlg
			Case 1		'当月			
				xSql = xSql & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
			Case 2		'翌月
				xSql = xSql & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
				Else					'翌月
					xSql = xSql & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				End If				
			End Select
			xSql = xSql & " AS 出庫差異金額"
					
		    '半製品の場合を考慮
		    xSql = xSql & " ,CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
		    xSql = xSql & "  CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"


			select case agintNengetuFlg
			case 1		'当月			
				xSql = xSql & ",SUM(G_在庫F.当月生産出庫数)" 
			case 2		'翌月
				xSql = xSql & ",SUM(G_在庫F.翌月生産出庫数)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & ",SUM(G_在庫F.当月生産出庫数)" 
				Else					'翌月
					xSql = xSql & ",SUM(G_在庫F.翌月生産出庫数)"
				End If				
			end select
			xSql = xSql & " AS 生産出庫数"

			select case agintNengetuFlg
			case 1		'当月			
				xSql = xSql & ",SUM(G_在庫F.当月生産出庫金額)" 
			case 2		'翌月
				xSql = xSql & ",SUM(G_在庫F.翌月生産出庫金額)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					xSql = xSql & ",SUM(G_在庫F.当月生産出庫金額)" 
				Else					'翌月
					xSql = xSql & ",SUM(G_在庫F.翌月生産出庫金額)"
				End If				
			end select
			xSql = xSql & " AS 生産出庫金額"

			xSql = xSql & ",CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) AS ﾛｽ管理対象区分"

			xSql = xSql & " FROM G_在庫F "
			
			If agintKensakuJyouken = 1 Then
				xSql = xSql & " LEFT JOIN M_部門 ON "
				xSql = xSql & "               G_在庫F.企業CD = M_部門.企業CD "
				xSql = xSql & "           AND G_在庫F.店舗CD = M_部門.店舗CD "
				xSql = xSql & "           AND G_在庫F.部門CD = M_部門.部門CD "
			End If
			
			xSql = xSql & " LEFT JOIN VM_企業店舗食材 "
			xSql = xSql & " LEFT JOIN M_大分類 ON "
			xSql = xSql & "               VM_企業店舗食材.企業CD = M_大分類.企業CD "
			xSql = xSql & "           AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & " LEFT JOIN M_中分類 ON "
			xSql = xSql & "               VM_企業店舗食材.企業CD = M_中分類.企業CD "
			xSql = xSql & "           AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
			xSql = xSql & "           AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON "
			xSql = xSql & "               G_在庫F.企業CD = VM_企業店舗食材.企業CD "
			xSql = xSql & "           AND G_在庫F.店舗CD = VM_企業店舗食材.店舗CD "
			xSql = xSql & "           AND G_在庫F.企業食材CD = VM_企業店舗食材.企業食材CD "
			xSql = xSql & " LEFT JOIN M_店舗 ON "
			xSql = xSql & "               M_店舗.企業CD = G_在庫F.企業CD "
			xSql = xSql & "           AND M_店舗.店舗CD = G_在庫F.店舗CD "
			xSql = xSql & " LEFT JOIN M_企業食材 ON "
			xSql = xSql & "               M_企業食材.企業CD     = G_在庫F.企業CD "
			xSql = xSql & "           AND M_企業食材.企業食材CD = G_在庫F.企業食材CD "

			xSql = xSql & " WHERE "
			
			Select Case agstrProcID
			Case "0"	'通常機能
				xSql = xSql & "     G_在庫F.企業CD = " & agintLogonKigyoCd
				xSql = xSql & " AND G_在庫F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
			Case "1"	'ｼﾞｰ機能
				xSql = xSql & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				xSql = xSql & "     + RIGHT('000'+ CONVERT(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				If aglngKigyoCd <> "0" Then
					xSql = xSql & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
			Case "2"	'ｻﾞｰ機能
				xSql = xSql & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				xSql = xSql & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				If aglngKigyoCd <> "0" Then
					xSql = xSql & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
			Case "3"	'SVR機能
				xSql = xSql & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				xSql = xSql & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				xSql = xSql & " AND G_在庫F.企業CD = " & aglngKigyoCd
			End Select
			
			'部門コード
			If aglngBumonCd <> "NOSELECT" Then
			    xSql = xSql & " AND G_在庫F.部門CD=" & aglngBumonCd
			Else
				xSql = xSql & " AND G_在庫F.部門CD >= 0"
			End If
			'大分類コード
			If aglngDaiBunruiCd <> "NOSELECT" Then
			    xSql = xSql & " AND VM_企業店舗食材.大分類CD = " & aglngDaiBunruiCd
			End If
			'中分類コード
			If aglngTyuuBunruiCd <> "NOSELECT" Then
			    xSql = xSql & " AND VM_企業店舗食材.中分類CD = " & aglngTyuuBunruiCd
			End If
			'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合
			If agintNengetuFlg = 3 Then
				xSql = xSql & " AND G_在庫F.年月 = '" & apstrYM & "'"
			End If
			
			If vstrHanseihinKbn <> "" Then
				xSql = xSql & " AND VM_企業店舗食材.半製品区分 = " & vstrHanseihinKbn
			End If
			
			'グループ集計--------------------------------
			xSql = xSql & " GROUP BY G_在庫F.企業CD"
			xSql = xSql & ",VM_企業店舗食材.企業名称"
			xSql = xSql & ",G_在庫F.店舗CD"
			xSql = xSql & ",M_店舗.店舗名称"
			If agintKensakuJyouken = 1 Then
				xSql = xSql & ",G_在庫F.部門CD"
				xSql = xSql & ",M_部門.部門名称"
			End If
			xSql = xSql & ",VM_企業店舗食材.大分類CD"
			xSql = xSql & ",M_大分類.大分類名称"
			xSql = xSql & ",VM_企業店舗食材.中分類CD"
			xSql = xSql & ",M_中分類.中分類名称"
			xSql = xSql & ",G_在庫F.企業食材CD"
			xSql = xSql & ",VM_企業店舗食材.企業食材名称"
			xSql = xSql & ",VM_企業店舗食材.新仕入先開始日"
			xSql = xSql & ",VM_企業店舗食材.新単価単位"
			xSql = xSql & ",VM_企業店舗食材.単価単位"
			xSql = xSql & ",VM_企業店舗食材.半製品区分"
			xSql = xSql & ",M_企業食材.本部在庫単位"
			'-------------------------------------------

			xSql = xSql & ") AS TableAAA ON"
			xSql = xSql & "     TableAAA.単価単位 = M_単位.単位CD "
			xSql = xSql & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄入力金額 <> 0) "
            xSql = xSql & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "

			If agintNengetuFlg <> 3 Then
				Exit For
			Else
				If aplngIdx = 1 Then
					xSql = xSql & " ) AS Tablebbb "
					'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合のグループ集計--------------------------------
					xSql = xSql & " GROUP BY 企業CD"
					xSql = xSql & "         ,店舗CD"
					xSql = xSql & "         ,店舗名称"
'					xSql = xSql & "         ,企業名称"
					xSql = xSql & "         ,部門CD"
					xSql = xSql & "         ,部門名称"
					xSql = xSql & "         ,大分類CD"
					xSql = xSql & "         ,大分類名称"
					xSql = xSql & "         ,中分類CD"
					xSql = xSql & "         ,中分類名称"
					xSql = xSql & "         ,企業食材CD"
					xSql = xSql & "         ,企業食材名称"
					xSql = xSql & "         ,単位名称"
					'-------------------------------------------
				End If
			End If
	    Next
		
    End If

    afCrtSQL = xSql
	
end Function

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
	xSql = xSql & ",生産出庫数"
	xSql = xSql & ",生産出庫金額"
	xSql = xSql & ",ﾛｽ管理対象区分"
	xSql = xSql & ",単位名称"
	xSql = xSql & ")"
	xSql = xSql & agstrSql
	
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
	case 1,SQL_DATA_NONE
		'検索データはありませんでした。
		apstrMsg = MSG_INF007
	case 2
		apstrMsg = "在庫関連にデータの不備がありました。"
	Case Else
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		apstrMsg = MSG_ERR001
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