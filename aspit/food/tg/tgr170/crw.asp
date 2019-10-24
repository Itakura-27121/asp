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
'*  版数　　　: 001
'*  機能概要　: 在庫単価計算区分取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	afGetTanka = false
	
	agstrSQL = "SELECT "
	agstrSQL = agstrSQL & " 単価計算区分"
	agstrSQL = agstrSQL & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	agstrSQL = agstrSQL & " WHERE 企業CD = " & aglngKigyoCd

	Select Case cfGetSearchData(agstrSQL,agintKeisanKbn,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTanka(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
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
    Dim apstrSQL        'SQL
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
	
	'SQL文作成
	apstrSQL = afCrtSQL(apintFlg)
    
    Select Case cfMkArraySearchData(apstrSQL,apstrResutl,apTemp,False)
    case SQL_SUCCESS
        If apstrResutl = 0 Then
            Exit Function
        End If
    Case SQL_DATA_NONE
        exit Function
    Case SQL_NG
		Call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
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
	Dim xobjSvf		'帳票エンジン
	Dim xTemp
	Dim xRetValue
	
	agstrSQL = "SELECT *"
	agstrSQL = agstrSQL & "," & agintKensakuJyouken & " AS 検索条件"
	agstrSQL = agstrSQL & " FROM SVG_食材ロス一覧"
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & SESSION.SessionID & "'" 
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
	'ﾜｰｸ作成時に移行
	'agstrSQL = agstrSQL & " AND ("
	'agstrSQL = agstrSQL & "         (ﾛｽ管理対象区分 = 1) "
	'agstrSQL = agstrSQL & "      OR (ﾛｽ管理対象区分 = 2  AND  廃棄出庫数 > 0) "
	'agstrSQL = agstrSQL & "      "
	'agstrSQL = agstrSQL & "     )"

	xRetValue = cfGetSearchData(agstrSQL,xTemp,True)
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
	
	If bRunSuccess Then ' 成功
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()

end sub

Function afCrtSQL(apintFlg)
'************************************************************************
'*  関数名      : Function afCrtSQL() 
'*  機能概要    : SQL文の作成
'*  引数        : apintFlg:0=存在チェック,1=データ取得
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2002/02/18 Ver 001 版数を001とする  by 宮城
'*              : 2014/05/23 Ver 002 金額計算参照項目見直し  by 樋野
'*              : Rev 15.3.6  ゼロ除算が発生する場合があるバグ修正 by 鈴木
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
    
    If apintFlg = 0 Then
		If agintKeisanKbn = "0" Then
			apstrFieldNM = "当月末最終仕入出庫単価"
			apstrFieldSnm = "前月末最終仕入単価"
			apstrFieldTnm = "当月末最終仕入単価"
		Else
			apstrFieldNM = "当月末月別総平均単価"
			apstrFieldSnm = "前月末月別総平均単価"
			apstrFieldTnm = "当月末月別総平均単価"
		End If
		'存在チェック
		agstrSQl = "SELECT TableAAA.*"
		agstrSQL = agstrSQL & ",M_単位.単位名称 FROM M_単位 RIGHT JOIN "
		agstrSQL = agstrSQL & "(SELECT "
		agstrSQL = agstrSQL & "        '" & SESSION.SessionID & "' AS SESSIONID"
		agstrSQL = agstrSQL & "        ,'" & agstrSysDate & "' AS 作成日時"
		agstrSQL = agstrSQL & "        ,'" & agstrHeader & "' AS 年月"
		agstrSQL = agstrSQL & "        ,G_在庫履歴F.企業CD"
		agstrSQL = agstrSQL & "        ,G_在庫履歴F.店舗CD,M_店舗.店舗名称"

		If agintKensakuJyouken = 1 Then
			agstrSQL = agstrSQL & "        ,G_在庫履歴F.部門CD,M_部門.部門名称"
		Else
			agstrSQL = agstrSQL & "        ,0 as 部門CD,'aaa' AS 部門名称"
		End If

		agstrSQL = agstrSQL & "        ,CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
		agstrSQL = agstrSQL & "        ,CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
		agstrSQL = agstrSQL & "        ,CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
		agstrSQL = agstrSQL & "        ,CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
		agstrSQL = agstrSQL & "        ,G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称"
		
		agstrSQL = agstrSQL & "        ,CASE WHEN (  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		agstrSQL = agstrSQL & "                    + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		agstrSQL = agstrSQL & "                    + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		agstrSQL = agstrSQL & "                    + SUM(G_在庫履歴F.当月生産入庫金額)"
		agstrSQL = agstrSQL & "                    - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")) = 0 THEN 0 "
		agstrSQL = agstrSQL & "              ELSE CASE WHEN SUM(   G_在庫履歴F.前月末棚卸数 + G_在庫履歴F.当月仕入入庫数 + G_在庫履歴F.当月本部移動入庫数"
		agstrSQL = agstrSQL & "                        + G_在庫履歴F.当月移動入庫数 - G_在庫履歴F.当月移動出庫数 - G_在庫履歴F.当月末棚卸数) = 0 THEN 0"
		agstrSQL = agstrSQL & "                    ELSE"
		agstrSQL = agstrSQL & "                         (  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ") + SUM(CONVERT(money,G_在庫履歴F.当月仕入入庫金額))"
		agstrSQL = agstrSQL & "                          + SUM(CONVERT(money,G_在庫履歴F.当月本部移動入庫金額)) + SUM(CONVERT(money,G_在庫履歴F.当月移動入庫金額)) "
		agstrSQL = agstrSQL & "                          - SUM(CONVERT(money,G_在庫履歴F.当月移動出庫金額))"
		agstrSQL = agstrSQL & "                          + SUM(G_在庫履歴F.当月生産入庫金額)"
		agstrSQL = agstrSQL & "                          - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & "))"
		agstrSQL = agstrSQL & "                          / (SUM(CONVERT(money,G_在庫履歴F.前月末棚卸数)) + SUM(CONVERT(money,G_在庫履歴F.当月仕入入庫数)) + SUM(CONVERT(money,G_在庫履歴F.当月本部移動入庫数))"
		agstrSQL = agstrSQL & "                          + SUM(CONVERT(money,G_在庫履歴F.当月移動入庫数)) - SUM(CONVERT(money,G_在庫履歴F.当月移動出庫数)) - SUM(CONVERT(money,G_在庫履歴F.当月末棚卸数)))"
		agstrSQL = agstrSQL & "              END"
		agstrSQL = agstrSQL & "         END AS 出庫単価"
		
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月売上出庫数) AS 売上出庫数"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月売上出庫金額) AS 売上出庫金額"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月入力出庫数) AS 出庫入力数"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月入力出庫金額) AS 出庫入力金額"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) AS 廃棄入力数"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月食材廃棄金額 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄金額 ) AS 廃棄入力金額"
		agstrSQL = agstrSQL & "        ,  SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) "
		agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + SUM(G_在庫履歴F.当月生産出庫数) AS 出庫数計数"
		'agstrSQL = agstrSQL & "        ,SUM((  G_在庫履歴F.当月売上出庫数 + G_在庫履歴F.当月入力出庫数 "
		'agstrSQL = agstrSQL & "              + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数 + G_在庫履歴F.当月生産出庫数) * G_在庫履歴F." & apstrFieldNM & ") AS 出庫数計金額"
		agstrSQL = agstrSQL & "        ,SUM(  G_在庫履歴F.当月売上出庫金額 + G_在庫履歴F.当月入力出庫金額 "
		agstrSQL = agstrSQL & "              + G_在庫履歴F.当月食材廃棄金額 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄金額 + G_在庫履歴F.当月生産出庫金額) AS 出庫数計金額"
		agstrSQL = agstrSQL & "        ,  SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) "
		agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月棚卸出庫数) + SUM(G_在庫履歴F.当月生産出庫数) AS 実棚出庫数"
		agstrSQL = agstrSQL & "        ,  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月移動入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		agstrSQL = agstrSQL & "         - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ")  AS 実棚出庫金額"
		'出庫差異数の考え方を変更!!
		'agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月棚卸出庫数) AS 出庫差異数"
		agstrSQL = agstrSQL & "        ,CASE WHEN CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) = 1 THEN"
		agstrSQL = agstrSQL & "         SUM(G_在庫履歴F.当月棚卸出庫数 + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数)"
		agstrSQL = agstrSQL & "         ELSE SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数)"
		agstrSQL = agstrSQL & "         END AS 出庫差異数"
		'出庫差異数の考え方を変更!!
		'agstrSQL = agstrSQL & "        ,  SUM(G_在庫履歴F.前月末棚卸数 * G_在庫履歴F." & apstrFieldSnm & ")"
		'agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月仕入入庫金額) + SUM(G_在庫履歴F.当月本部移動入庫金額)"
		'agstrSQL = agstrSQL & "         + SUM(G_在庫履歴F.当月移動入庫金額) + SUM(G_在庫履歴F.当月生産入庫金額) - SUM(G_在庫履歴F.当月移動出庫金額)"
		'agstrSQL = agstrSQL & "         - SUM(((G_在庫履歴F.当月売上出庫数) + (G_在庫履歴F.当月入力出庫数)"
		'agstrSQL = agstrSQL & "         + (G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + (G_在庫履歴F.当月食材廃棄数)"
		'agstrSQL = agstrSQL & "         + (G_在庫履歴F.当月生産出庫数))"
		'agstrSQL = agstrSQL & "         * G_在庫履歴F." & apstrFieldNM & ")"
		'agstrSQL = agstrSQL & "         - SUM(G_在庫履歴F.当月末棚卸数 * G_在庫履歴F." & apstrFieldTnm & ") AS 出庫差異金額"
		agstrSQL = agstrSQL & "         , SUM(G_在庫履歴F.当月棚卸出庫金額) AS 出庫差異金額 "
		'半製品の場合を考慮
		'agstrSQL = agstrSQL & "        ,CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
		agstrSQL = agstrSQL & "         ,CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
		agstrSQL = agstrSQL & "          CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"

		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月生産出庫数) AS 生産出庫数"
		agstrSQL = agstrSQL & "        ,SUM(G_在庫履歴F.当月生産出庫金額) AS 生産出庫金額"
		agstrSQL = agstrSQL & "        ,CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) AS ﾛｽ管理対象区分"

		agstrSQL = agstrSQL & "   FROM G_在庫履歴F "

		If agintKensakuJyouken = 1 Then
			agstrSQL = agstrSQL & " LEFT JOIN M_部門 ON "
			agstrSQL = agstrSQL & "               G_在庫履歴F.企業CD = M_部門.企業CD "
			agstrSQL = agstrSQL & "           AND G_在庫履歴F.店舗CD = M_部門.店舗CD "
			agstrSQL = agstrSQL & "           AND G_在庫履歴F.部門CD = M_部門.部門CD "
		End If

		agstrSQL = agstrSQL & " LEFT JOIN VM_企業店舗食材 "
		agstrSQL = agstrSQL & " LEFT JOIN M_大分類 ON "
		agstrSQL = agstrSQL & "               VM_企業店舗食材.企業CD = M_大分類.企業CD "
		agstrSQL = agstrSQL & "           AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		agstrSQL = agstrSQL & " LEFT JOIN M_中分類 ON "
		agstrSQL = agstrSQL & "               VM_企業店舗食材.企業CD = M_中分類.企業CD "
		agstrSQL = agstrSQL & "           AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
		agstrSQL = agstrSQL & "           AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON"
		agstrSQL = agstrSQL & "               G_在庫履歴F.企業CD = VM_企業店舗食材.企業CD "
		agstrSQL = agstrSQL & "           AND G_在庫履歴F.店舗CD = VM_企業店舗食材.店舗CD "
		agstrSQL = agstrSQL & "           AND G_在庫履歴F.企業食材CD = VM_企業店舗食材.企業食材CD "
		agstrSQL = agstrSQL & " LEFT JOIN M_店舗 ON "
		agstrSQL = agstrSQL & "               M_店舗.企業CD = G_在庫履歴F.企業CD "
		agstrSQL = agstrSQL & "           AND M_店舗.店舗CD = G_在庫履歴F.店舗CD "

		agstrSQL = agstrSQL & " LEFT JOIN M_企業食材 ON "
		agstrSQL = agstrSQL & "           M_企業食材.企業CD     = G_在庫履歴F.企業CD "
		agstrSQL = agstrSQL & "       AND M_企業食材.企業食材CD = G_在庫履歴F.企業食材CD "

		agstrSQL = agstrSQL & " WHERE "
		
		Select Case agstrProcID
		Case "0"	'通常機能
			agstrSQL = agstrSQL & "     G_在庫履歴F.企業CD = " & agintLogonKigyoCd
			agstrSQL = agstrSQL & " AND G_在庫履歴F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1"	'ｼﾞｰ機能
			agstrSQL = agstrSQL & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		Case "2"	'ｻﾞｰ機能
			agstrSQL = agstrSQL & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		Case "3"	'SVR機能
			agstrSQL = agstrSQL & "   right('000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " + right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
		End Select
		
        '部門コード
        If aglngBumonCd <> "NOSELECT" Then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD=" & aglngBumonCd
        Else
			agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD >= 0"
        End If
        '大分類コード
        If aglngDaiBunruiCd <> "NOSELECT" Then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
        End If
        '中分類コード
        If aglngTyuuBunruiCd <> "NOSELECT" Then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
        End If
        '年月
        If agstrNengetu <> "" Then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.年月='" & agstrNengetu & "' "
        End If
        '管理対象外の食材は含まない ↓最後のwhere句に移動
 		'agstrSQL = agstrSQL & " AND M_企業食材.ロス管理対象区分 <> 0 "
       
        'グループ集計--------------------------------
        agstrSQl = agstrSQL & " GROUP BY G_在庫履歴F.企業CD"
        agstrSQl = agstrSQL & "         ,VM_企業店舗食材.企業名称"
        agstrSQl = agstrSQL & "         ,G_在庫履歴F.店舗CD"
        agstrSQl = agstrSQL & "         ,M_店舗.店舗名称"

        If agintKensakuJyouken = 1 Then
			agstrSQl = agstrSQL & ",G_在庫履歴F.部門CD"
			agstrSQl = agstrSQL & ",M_部門.部門名称"
        End If

        agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD"
        agstrSQl = agstrSQL & ",M_大分類.大分類名称"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.中分類CD"
        agstrSQl = agstrSQL & ",M_中分類.中分類名称"
        agstrSQl = agstrSQL & ",G_在庫履歴F.企業食材CD"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.企業食材名称"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.新仕入先開始日"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.単価単位"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.半製品区分"
        agstrSQl = agstrSQL & ",M_企業食材.本部在庫単位"
        '-------------------------------------------

        agstrSQl = agstrSQL & ") AS TableAAA ON"
        agstrSQl = agstrSQL & " TableAAA.単価単位 = M_単位.単位CD "

		'棚ロスありきの考えを変更
		'agstrSQl = agstrSQL & " WHERE     TableAAA.出庫数計金額 <> 0 "
		'agstrSQl = agstrSQL & "       AND TableAAA.出庫差異金額 <> 0 "
		agstrSQl = agstrSQL & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄入力金額 <> 0) "
		'agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.出庫数計金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "
        agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "
      
		If agintKensakuJyouken = 0 Then
			agstrSQL = agstrSQL & " ORDER BY 店舗CD"
			agstrSQL = agstrSQL & "         ,大分類CD"
			agstrSQL = agstrSQL & "         ,中分類CD"
			agstrSQL = agstrSQL & "         ,企業食材CD "
		Else
			agstrSQL = agstrSQL & " ORDER BY 店舗CD"
			agstrSQL = agstrSQL & "         ,部門CD"
			agstrSQL = agstrSQL & "         ,大分類CD"
			agstrSQL = agstrSQL & "         ,中分類CD"
			agstrSQL = agstrSQL & "         ,企業食材CD "
		End If
        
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
		
		agstrSQL = ""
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

					agstrSQL = agstrSQL & " SELECT "
					agstrSQL = agstrSQL & "        MAX(SESSIONID)"
					agstrSQL = agstrSQL & "       ,MAX(作成日時)"
					agstrSQL = agstrSQL & "       ,MAX(年月)"
					agstrSQL = agstrSQL & "       ,企業CD"
					agstrSQL = agstrSQL & "       ,店舗CD"
					agstrSQL = agstrSQL & "       ,店舗名称"
					agstrSQL = agstrSQL & "       ,部門CD"
					agstrSQL = agstrSQL & "       ,部門名称"
					agstrSQL = agstrSQL & "       ,大分類CD"
					agstrSQL = agstrSQL & "       ,大分類名称"
					agstrSQL = agstrSQL & "       ,中分類CD"
					agstrSQL = agstrSQL & "       ,中分類名称"
					agstrSQL = agstrSQL & "       ,企業食材CD"
					agstrSQL = agstrSQL & "       ,企業食材名称"
					agstrSQL = agstrSQL & "       ,CASE WHEN SUM(CONVERT(money,分子)) = 0 THEN 0 "
					agstrSQL = agstrSQL & "             ELSE "
					agstrSQL = agstrSQL & "                  CASE WHEN SUM(分母) = 0 THEN SUM(最終仕入単価) "
					agstrSQL = agstrSQL & "                       ELSE SUM(CONVERT(money,分子)) / SUM(分母) "
					agstrSQL = agstrSQL & "                  END "
					agstrSQL = agstrSQL & "        END AS 出庫単価 "
					agstrSQL = agstrSQL & "       ,SUM(売上出庫数)   AS 売上出庫数"
					agstrSQL = agstrSQL & "       ,SUM(売上出庫金額) AS 売上出庫金額"
					agstrSQL = agstrSQL & "       ,SUM(出庫入力数)   AS 出庫入力数"
					agstrSQL = agstrSQL & "       ,SUM(出庫入力金額) AS 出庫入力金額"
					agstrSQL = agstrSQL & "       ,SUM(廃棄入力数)   AS 廃棄入力数"
					agstrSQL = agstrSQL & "       ,SUM(廃棄入力金額) AS 廃棄入力金額"
					agstrSQL = agstrSQL & "       ,SUM(出庫数計数)   AS 出庫数計数"
					agstrSQL = agstrSQL & "       ,SUM(出庫数計金額) AS 出庫数計金額"
					agstrSQL = agstrSQL & "       ,SUM(実棚出庫数)   AS 実棚出庫数"
					agstrSQL = agstrSQL & "       ,SUM(実棚出庫金額) AS 実棚出庫金額"
					agstrSQL = agstrSQL & "       ,SUM(出庫差異数)   AS 出庫差異数"
					agstrSQL = agstrSQL & "       ,SUM(出庫差異金額) AS 出庫差異金額"
					agstrSQL = agstrSQL & "       ,MAX(単価単位)"
					agstrSQL = agstrSQL & "       ,SUM(生産出庫数)   AS 生産出庫数"
					agstrSQL = agstrSQL & "       ,SUM(生産出庫金額) AS 生産出庫金額"
					agstrSQL = agstrSQL & "       ,MAX(ﾛｽ管理対象区分) AS ﾛｽ管理対象区分"
					agstrSQL = agstrSQL & "       ,MAX(単位名称) AS 単位名称"
					agstrSQL = agstrSQL & " FROM ("
				Else
					apstrFieldNM = "翌月"
					apstrYM = format(dateadd("m",-1,agstrNengetu),"yyyy/mm")
					agstrSQL = agstrSQL & " UNION "
				End If
			End Select

			'データ取得
			agstrSQL = agstrSQL & "SELECT TableAAA.*"
			agstrSQL = agstrSQL & "      ,M_単位.単位名称 FROM M_単位 RIGHT JOIN "
			agstrSQL = agstrSQL & "      (SELECT"
			agstrSQL = agstrSQL & "              '" & SESSION.SessionID & "' as SESSIONID"
			agstrSQL = agstrSQL & "             ,'" & agstrSysDate & "' as 作成日時"
			agstrSQL = agstrSQL & "             ,'" & agstrHeader & "' as 年月"
			agstrSQL = agstrSQL & "             ,G_在庫F.企業CD"
			agstrSQL = agstrSQL & "             ,G_在庫F.店舗CD,M_店舗.店舗名称"

			If agintKensakuJyouken = 1 Then
				agstrSQL = agstrSQL & ",G_在庫F.部門CD"
				agstrSQL = agstrSQL & ",M_部門.部門名称"
			Else
				agstrSQL = agstrSQL & ",0 AS 部門CD"
				agstrSQL = agstrSQL & ",'aaa' AS 部門名称"
			End If
			
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
			agstrSQL = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称"
			
			Select Case agintNengetuFlg
			Case 1		'当月
				agstrSQL = agstrSQL & ",CASE WHEN   SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
				agstrSQL = agstrSQL & "           - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		        agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
				agstrSQL = agstrSQL & "           - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) = 0 THEN 0 "
				agstrSQL = agstrSQL & "      ELSE "
				agstrSQL = agstrSQL & "           CASE WHEN   SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.当月仕入入庫数)) "
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.当月本部移動入庫数))"
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
				agstrSQL = agstrSQL & "                     - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
				agstrSQL = agstrSQL & "                     - SUM(" & apstrTouZan & ") = 0 THEN SUM(G_在庫F.当月末最終仕入単価) "
				agstrSQL = agstrSQL & "                ELSE "
				agstrSQL = agstrSQL & "                      (  SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
				agstrSQL = agstrSQL & "                       + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
				agstrSQL = agstrSQL & "                       + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
				agstrSQL = agstrSQL & "                       + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
				agstrSQL = agstrSQL & "                       - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		        agstrSQL = agstrSQL & "                       + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
				agstrSQL = agstrSQL & "                       - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				agstrSQL = agstrSQL & "                      ) "
				agstrSQL = agstrSQL & "                      / (  SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
				agstrSQL = agstrSQL & "                         + SUM(CONVERT(money,G_在庫F.当月仕入入庫数)) "
				agstrSQL = agstrSQL & "                         + SUM(CONVERT(money,G_在庫F.当月本部移動入庫数))"
				agstrSQL = agstrSQL & "                         + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
				agstrSQL = agstrSQL & "                         - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
				agstrSQL = agstrSQL & "                         - SUM(" & apstrTouZan & ")"
				agstrSQL = agstrSQL & "                        ) "
				agstrSQL = agstrSQL & "           END "
				agstrSQL = agstrSQL & " END AS 出庫単価"				
			Case 2		'翌月
				agstrSQL = agstrSQL & ",CASE WHEN   SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
				agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
				agstrSQL = agstrSQL & "           - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		        agstrSQL = agstrSQL & "           + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
				agstrSQL = agstrSQL & "           - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価) = 0 THEN 0 "
				agstrSQL = agstrSQL & " ELSE "
				agstrSQL = agstrSQL & "           CASE WHEN   SUM(" & apstrTouZan & ") "
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
				agstrSQL = agstrSQL & "                     + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
				agstrSQL = agstrSQL & "                     - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
				agstrSQL = agstrSQL & "                     - SUM(" & apstrYokuZan & ") = 0 THEN SUM(G_在庫F.翌月末最終仕入単価) "
				agstrSQL = agstrSQL & "                ELSE (  SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
				agstrSQL = agstrSQL & "                      + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
				agstrSQL = agstrSQL & "                      + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
				agstrSQL = agstrSQL & "                      + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
				agstrSQL = agstrSQL & "                      - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		        agstrSQL = agstrSQL & "                      + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
				agstrSQL = agstrSQL & "                      - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				agstrSQL = agstrSQL & "                     )"
				agstrSQL = agstrSQL & "                     / (  SUM(" & apstrTouZan & ") "
				agstrSQL = agstrSQL & "                        + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
				agstrSQL = agstrSQL & "                        + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
				agstrSQL = agstrSQL & "                        + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
				agstrSQL = agstrSQL & "                        - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
				agstrSQL = agstrSQL & "                        - SUM(" & apstrYokuZan & ")"
				agstrSQL = agstrSQL & "                       ) "
				agstrSQL = agstrSQL & "      END "
				agstrSQL = agstrSQL & " END AS 出庫単価"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & ",  SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ") "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月仕入入庫金額)) "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月本部移動入庫金額)) "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月移動入庫金額)) "
					agstrSQL = agstrSQL & " - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
		            agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月生産入庫金額))"
					''agstrSQL = agstrSQL & " - SUM(CONVERT(money,G_在庫F.当月移動出庫金額)) "
					agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価) "
					agstrSQL = agstrSQL & " AS 分子"
						 
					agstrSQL = agstrSQL & ",  SUM(CONVERT(money,G_在庫F.前月末棚卸数)) "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月仕入入庫数))"
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.当月移動入庫数)) "
					agstrSQL = agstrSQL & " - SUM(CONVERT(money,G_在庫F.当月移動出庫数)) "
					agstrSQL = agstrSQL & " - SUM(" & apstrTouZan & ")"
					agstrSQL = agstrSQL & " AS 分母"
					
				Else					'翌月
					agstrSQL = agstrSQL & ",  SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)"
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月仕入入庫金額)) "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫金額))"
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月移動入庫金額)) "
					agstrSQL = agstrSQL & " - SUM(CONVERT(money,G_在庫F.翌月移動出庫金額))"
		            agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月生産入庫金額))"
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
					agstrSQL = agstrSQL & " AS 分子"
					
					agstrSQL = agstrSQL & ",  SUM(" & apstrTouZan & ") "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月仕入入庫数)) "
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月本部移動入庫数))"
					agstrSQL = agstrSQL & " + SUM(CONVERT(money,G_在庫F.翌月移動入庫数)) "
					agstrSQL = agstrSQL & " - SUM(CONVERT(money,G_在庫F.翌月移動出庫数)) "
					agstrSQL = agstrSQL & " - SUM(" & apstrYokuZan & ")"
					agstrSQL = agstrSQL & " AS 分母"
					
				End If
                '当月末最終仕入出庫単価の計算式で分母が0の場合にこちらの単価を表示
			    select case agintNengetuFlg
			    case 1		'当月			
				    agstrSQL = agstrSQL & ",SUM(G_在庫F.当月末最終仕入単価)" 
			    case 2		'翌月
				    agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月末最終仕入単価)"
			    case 3		'締年月なし
				    If aplngIdx = 0 Then	'当月
					    agstrSQL = agstrSQL & ",SUM(G_在庫F.当月末最終仕入単価)" 
				    Else					'翌月
					    agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月末最終仕入単価)"
				    End If				
			    end select
			    agstrSQL = agstrSQL & " AS 最終仕入単価"
			End Select
			
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数)   AS 売上出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) AS 売上出庫金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫数)   AS 出庫入力数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) AS 出庫入力金額"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)            AS 廃棄入力数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)   AS 廃棄入力金額"
			agstrSQL = agstrSQL & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫数) AS 出庫数計数"
			agstrSQL = agstrSQL & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫金額) + SUM(G_在庫F." & apstrFieldNM & "入力出庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫金額) AS 出庫数計金額"
			agstrSQL = agstrSQL & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫数) + SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 実棚出庫数"
			
			'実棚出庫金額
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			case 2		'翌月
				agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				Else					'翌月
					agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				End If				
			end select
			
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) "
			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
			case 2		'翌月
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") *  G_在庫F.当月末最終仕入単価)" 
				Else					'翌月
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				End If				
			end select
			agstrSQL = agstrSQL & " AS 実棚出庫金額"
			'出庫差異の考え方を変更!!
			'agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 出庫差異数"
			agstrSQL = agstrSQL & ",CASE WHEN CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) = 1 THEN"
			agstrSQL = agstrSQL & " SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数 + G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			agstrSQL = agstrSQL & " ELSE SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			agstrSQL = agstrSQL & " END AS 出庫差異数"
			
			'出庫差異金額
			Select Case agintNengetuFlg
			Case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"			
			Case 2		'翌月
				agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.前月末棚卸数 * G_在庫F." & apstrFieldSnm & ")"
				Else					'翌月
					agstrSQL = agstrSQL & ",SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)"
				End If				
			End Select

			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "仕入入庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "本部移動入庫金額) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "移動入庫金額)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "生産入庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "移動出庫金額) "
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "売上出庫金額)"
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "生産出庫金額) "
			agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "入力出庫金額) "
			'出庫差異の考え方を変更!!
			'agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄金額)"
			'agstrSQL = agstrSQL & " - SUM(G_在庫F." & apstrFieldNM & "食材廃棄金額)"

			Select Case agintNengetuFlg
			Case 1		'当月			
				agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
			Case 2		'翌月
				agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
			Case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & " - SUM((" & apstrTouZan & ") * G_在庫F.当月末最終仕入単価)" 
				Else					'翌月
					agstrSQL = agstrSQL & " - SUM((" & apstrYokuZan & ") * G_在庫F.翌月末最終仕入単価)"
				End If				
			End Select
			agstrSQL = agstrSQL & " AS 出庫差異金額"
					
		    '半製品の場合を考慮
		    'agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
		    agstrSQL = agstrSQL & " ,CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
		    agstrSQL = agstrSQL & "  CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"


			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫数)" 
			case 2		'翌月
				agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫数)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫数)" 
				Else					'翌月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫数)"
				End If				
			end select
			agstrSQL = agstrSQL & " AS 生産出庫数"

			select case agintNengetuFlg
			case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫金額)" 
			case 2		'翌月
				agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫金額)"
			case 3		'締年月なし
				If aplngIdx = 0 Then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫金額)" 
				Else					'翌月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫金額)"
				End If				
			end select
			agstrSQL = agstrSQL & " AS 生産出庫金額"

			agstrSQL = agstrSQL & ",CONVERT(numeric,ISNULL(MAX(M_企業食材.ロス管理対象区分),1)) AS ﾛｽ管理対象区分"

			agstrSQL = agstrSQL & " FROM G_在庫F "
			
			If agintKensakuJyouken = 1 Then
				agstrSQL = agstrSQL & " LEFT JOIN M_部門 ON "
				agstrSQL = agstrSQL & "               G_在庫F.企業CD = M_部門.企業CD "
				agstrSQL = agstrSQL & "           AND G_在庫F.店舗CD = M_部門.店舗CD "
				agstrSQL = agstrSQL & "           AND G_在庫F.部門CD = M_部門.部門CD "
			End If
			
			agstrSQL = agstrSQL & " LEFT JOIN VM_企業店舗食材 "
			agstrSQL = agstrSQL & " LEFT JOIN M_大分類 ON "
			agstrSQL = agstrSQL & "               VM_企業店舗食材.企業CD = M_大分類.企業CD "
			agstrSQL = agstrSQL & "           AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			agstrSQL = agstrSQL & " LEFT JOIN M_中分類 ON "
			agstrSQL = agstrSQL & "               VM_企業店舗食材.企業CD = M_中分類.企業CD "
			agstrSQL = agstrSQL & "           AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
			agstrSQL = agstrSQL & "           AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON "
			agstrSQL = agstrSQL & "               G_在庫F.企業CD = VM_企業店舗食材.企業CD "
			agstrSQL = agstrSQL & "           AND G_在庫F.店舗CD = VM_企業店舗食材.店舗CD "
			agstrSQL = agstrSQL & "           AND G_在庫F.企業食材CD = VM_企業店舗食材.企業食材CD "
			agstrSQL = agstrSQL & " LEFT JOIN M_店舗 ON "
			agstrSQL = agstrSQL & "               M_店舗.企業CD = G_在庫F.企業CD "
			agstrSQL = agstrSQL & "           AND M_店舗.店舗CD = G_在庫F.店舗CD "
			agstrSQL = agstrSQL & " LEFT JOIN M_企業食材 ON "
			agstrSQL = agstrSQL & "               M_企業食材.企業CD     = G_在庫F.企業CD "
			agstrSQL = agstrSQL & "           AND M_企業食材.企業食材CD = G_在庫F.企業食材CD "

			agstrSQL = agstrSQL & " WHERE "
			
			Select Case agstrProcID
			Case "0"	'通常機能
				agstrSQL = agstrSQL & "     G_在庫F.企業CD = " & agintLogonKigyoCd
				agstrSQL = agstrSQL & " AND G_在庫F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
			Case "1"	'ｼﾞｰ機能
				agstrSQL = agstrSQL & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
			Case "2"	'ｻﾞｰ機能
				agstrSQL = agstrSQL & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
			Case "3"	'SVR機能
				agstrSQL = agstrSQL & "       RIGHT('000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
				agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
			End Select
			
			'部門コード
			If aglngBumonCd <> "NOSELECT" Then
			    agstrSQL = agstrSQL & " AND G_在庫F.部門CD=" & aglngBumonCd
			Else
				agstrSQL = agstrSQL & " AND G_在庫F.部門CD >= 0"
			End If
			'大分類コード
			If aglngDaiBunruiCd <> "NOSELECT" Then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD = " & aglngDaiBunruiCd
			End If
			'中分類コード
			If aglngTyuuBunruiCd <> "NOSELECT" Then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD = " & aglngTyuuBunruiCd
			End If
			'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合
			If agintNengetuFlg = 3 Then
				agstrSQL = agstrSQL & " AND G_在庫F.年月 = '" & apstrYM & "'"
			End If
			'管理対象外の食材は含まない ↓最後のwhere句に移動
 			'agstrSQL = agstrSQL & " AND M_企業食材.ロス管理対象区分 <> 0 "

			'グループ集計--------------------------------
			agstrSQl = agstrSQL & " GROUP BY G_在庫F.企業CD"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.企業名称"
			agstrSQl = agstrSQL & ",G_在庫F.店舗CD"
			agstrSQl = agstrSQL & ",M_店舗.店舗名称"
			If agintKensakuJyouken = 1 Then
				agstrSQl = agstrSQL & ",G_在庫F.部門CD"
				agstrSQl = agstrSQL & ",M_部門.部門名称"
			End If
			agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD"
			agstrSQl = agstrSQL & ",M_大分類.大分類名称"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.中分類CD"
			agstrSQl = agstrSQL & ",M_中分類.中分類名称"
			agstrSQl = agstrSQL & ",G_在庫F.企業食材CD"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.企業食材名称"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.新仕入先開始日"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.単価単位"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.半製品区分"
			agstrSQl = agstrSQL & ",M_企業食材.本部在庫単位"
			'-------------------------------------------

			agstrSQl = agstrSQL & ") AS TableAAA ON"
			agstrSQl = agstrSQL & "     TableAAA.単価単位 = M_単位.単位CD "
			'棚ロスありきの考えを変更
			'agstrSQl = agstrSQL & " WHERE TableAAA.出庫数計金額 <> 0 "
			'agstrSQl = agstrSQL & "   AND TableAAA.出庫差異金額 <> 0 "
			agstrSQl = agstrSQL & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄入力金額 <> 0) "
			'agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.出庫数計金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "
            agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫金額 <> 0 AND TableAAA.出庫差異金額 <> 0) OR (TableAAA.廃棄入力金額 <> 0))) "

			If agintNengetuFlg <> 3 Then
				Exit For
			Else
				If aplngIdx = 1 Then
					agstrSQl = agstrSQL & " ) AS Tablebbb "
					'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合のグループ集計--------------------------------
					agstrSQl = agstrSQL & " GROUP BY 企業CD"
					agstrSQl = agstrSQL & "         ,店舗CD"
					agstrSQl = agstrSQL & "         ,店舗名称"
'					agstrSQl = agstrSQL & "         ,企業名称"
					agstrSQl = agstrSQL & "         ,部門CD"
					agstrSQl = agstrSQL & "         ,部門名称"
					agstrSQl = agstrSQL & "         ,大分類CD"
					agstrSQl = agstrSQL & "         ,大分類名称"
					agstrSQl = agstrSQL & "         ,中分類CD"
					agstrSQl = agstrSQL & "         ,中分類名称"
					agstrSQl = agstrSQL & "         ,企業食材CD"
					agstrSQl = agstrSQL & "         ,企業食材名称"
					agstrSQl = agstrSQL & "         ,単位名称"
					'-------------------------------------------
				End If
			End If
	    Next

	    If agintKensakuJyouken = 0 Then
			agstrSQL = agstrSQL & " ORDER BY 店舗CD"
			agstrSQl = agstrSQL & "         ,大分類CD"
			agstrSQl = agstrSQL & "         ,中分類CD"
			agstrSQl = agstrSQL & "         ,企業食材CD "
		Else
			agstrSQL = agstrSQL & " ORDER BY 店舗CD"
			agstrSQl = agstrSQL & "         ,部門CD"
			agstrSQl = agstrSQL & "         ,大分類CD"
			agstrSQl = agstrSQL & "         ,中分類CD"
			agstrSQl = agstrSQL & "         ,企業食材CD "
		End If
    End If

    afCrtSQL = agstrSQL
	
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