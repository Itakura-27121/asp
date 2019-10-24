<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : 
'*  更新履歴    : Rev 13.7.18 アイビー向け開発のためggr180より分割し作成 by 江崎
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
    Dim agintGetudoFlg
    Dim agintNendoFlg
    Dim agstrSyonichi						'対象月初め
    Dim agstrGetumatu						'対象月末日
    Dim agstrKessanD						'決算日
	Dim agstrKessanM						'決算月
	Dim agstrShimebi						'締日
    Dim agintNengetuFlg						'対象年月処理別
    Dim agstrHeader							'レポートヘッダー
    Dim agstrSessionID
    Dim agstrSysDate
	Dim agstrError	
	Dim agintFlg							'在庫or在庫履歴判断用フラグ
	Dim agstrMZaikoFlg						'M_在庫ｺﾝﾄﾛｰﾙ存在判断Flg
	Dim agstrSQL_GK							'総合計SQL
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
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintjdx
Dim apintidx
Dim xKigyoData()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'情報取得
	If Not afGetParams Then Exit Sub
	
	'検索年月度の月末日取得
	If Not afGetMatubi Then Exit Sub
	
	'-------------ワークファイル作成処理
	'データベース接続
	If Not cfConnectDatabase Then
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrSysDate)
	End If
	
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	
	For apintjdx = 0 To UBound(agstrKigyoData)
		aglngKigyoCd = agstrKigyoData(apintjdx)
		Erase xKigyoData
		
		'企業情報取得
		If afGetKigyo(xKigyoData) Then
			
			'企業毎変数に値を設定
			agintKeisanKbn = xKigyoData(4,0)		'単価計算区分
			If xKigyoData(5,0) = "" Then
				agstrShime = Format(Now,"yyyy/mm")		'締年月
			Else
				agstrShime = xKigyoData(5,0)			'締年月
			End If

			agintNengetuFlg = 0
			If agstrMZaikoFlg = 0 then
				If agstrShime >= agstrNengetu then
					agintFlg = 0					'在庫履歴指定
				Else
					agintFlg = 1					'在庫指定
				End If
				If format(dateadd("m",1,agstrShime),"yyyy/mm") = agstrNengetu then
					agintNengetuFlg = 1				'当月(在庫F指定)
				else
					agintNengetuFlg = 2				'翌月(在庫F指定)
				End If
			else
				agintNengetuFlg = 3					'入力月の当月＆入力月-1の翌月(在庫F指定)
			End If

			For apintidx = 0 To 3
				Select Case apintidx
				Case 0
					'食材データ登録
					agstrError =  afInsSyokuzai(agintFlg)
				Case 1
					'メニューデータ登録
					agstrError = afInsMenu()
				Case 2
					'メニューデータ更新
					agstrError = afUpdMenu()
				Case 3
					'ロスデータ登録
					agstrError =  afInsLoss()
				End Select
				If agstrError <> True Then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					'接続解除
					Call cfCloseDatabase
					Call asErrorHTML(SQL_NG)
					Exit Sub
				End If
				
			Next
			
		End If
		
		Call csSetPGSTATUS_Bar(1)
		
	Next
	
	'企業CDL、企業名称L、企業名称R更新
	If Not afUpdateWorkDataDisplayName Then
		objConn.CommitTrans
		Call cfCloseDatabase
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'総合計データ登録
	If Not afInsSougou Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	'接続解除
	Call cfCloseDatabase
	'----------------------------------
	
	Call csSetPGSTATUS_Bar(3)
	
    '存在チェック
    If Not afChkExist Then Exit Sub
        
    '帳票作成
    Call asCrtReport

End Sub

Function afGetParams()
'************************************************************************
'*  関数名　　: Function afGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ
	
	afGetParams = false
	
	'セッションID
	agstrSessionID = session.SessionID
	'システム日付を取得
	agstrSysDate = cfSetDatetime()
	'プロセスID
	agstrProcID = Right(Session("PROCID"),1)
	'ﾛｸﾞｲﾝﾕｰｻﾞID
	agstrUserID = Session("LogonID")
	'検索条件
	agintKensakuJyouken = Request("radKensakuJyouken")
	'ﾛｸﾞｲﾝ企業CD
	agintLogonKigyoCd = Session("wk_ComCD")
    
    '店舗コード&企業コード
    If Request("selTenpo") = "000000000000" Or Request("selTenpo") = "NOSELECT" Then
		aglngTenpoCd = "NOSELECT"
		agstrKigyoTenpoCSV = Request("AllTenpoCSV")
		If Request("selKigyo") = 0 Then
			agstrKigyoData = Split(Request("AllKigyoCSV"),",")
		Else
			agstrKigyoData = Split(Request("selKigyo"),",")
		End If
    Else
		aglngTenpoCd = Request("selTenpo")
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
    If aglngDaiBunruiCd = "" then
        aglngDaiBunruiCd = "NOSELECT"
    End If    
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    If aglngTyuuBunruiCd = "" then
        aglngTyuuBunruiCd = "NOSELECT"
    End If
	
    '検索対象年月
    agstrNengetu = request("Taisho_Year") & "/" & right("00" & request("Taisho_Month"),2)
    
    '在庫締年月
    agstrShime = request("hidShime")
    
    '決算月日
    agstrKessanM = request("hidKessanM")
    agstrKessanD = request("hidKessanD")
    agstrShimebi = request("hidShimebi")
    
    '年度フラグ・月度フラグ
    agintNendoFlg = request("hidNendoFlg")
    agintGetudoFlg = request("hidGetudoFlg")
    
    '在庫ｺﾝﾄﾛｰﾙMの有無(0:あり1:なし)
    agstrMZaikoFlg = request("hidMZaikoFlg")
    
    agintFlg = 1		'デフォルト(在庫F指定)
	
	afGetParams = true
	
End Function

Function afGetKigyo(xpArray())
'************************************************************************
'*  関数名　　: Function afGetKigyo(xpArray) 
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: xpArray()
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt

	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 単価計算区分"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & "    ON M_企業.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case agstrProcID
		Case "0"
			'通常機能の場合
			xSql = xSql & "   AND M_店舗.企業CD = " & agintLogonKigyoCd
			xSql = xSql & "   AND M_店舗.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1", "2"
			'ｼﾞｰｻﾞｰ機能の場合
			If aglngKigyoCd <> "0" Then
				xSql = xSql & "   AND M_企業.企業CD = " & aglngKigyoCd
			End If
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"
			'SVR機能の場合
			If aglngKigyoCd <> "0" Then
				xSql = xSql & "   AND M_企業.企業CD = " & aglngKigyoCd
			End If
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xpArray, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
	End Select
	
	afGetKigyo = True
End Function

Function afGetMatubi()
'************************************************************************
'*  関数名　　: Function afGetMatubi() 
'*  版数　　　: 001
'*  機能概要　: 対象年月度の月末日取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim Temp
	
	afGetMatubi = false
	
	Call csGetGetudoDate(agstrNengetu,agstrShimebi,agintGetudoFlg,agstrSyonichi,agstrGetumatu)
	
	If agstrGetumatu = "" then 
		Call asErrorHTML(SQL_NG)
		exit function
	End If
	
	agstrHeader = left(agstrNengetu,4) & "年" & right(agstrNengetu,2) & "月度"
	agstrHeader = agstrHeader & " (" & format(agstrSyonichi,"yyyy年mm月dd日") & " ～ " & format(agstrGetumatu,"yyyy年mm月dd日") & ")"
	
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
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	afGetTanka = false
	
	agstrSQL = "SELECT 単価計算区分"
	agstrSQL = "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	agstrSQL = " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfGetSearchData(agstrSQL,agintKeisanKbn,False)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTanka(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		Call asErrorHTML(2)
		exit function
	end select
	
	afGetTanka = true
End Function

Function afInsSyokuzai(apintFlg)
'************************************************************************
'*  関数名　　: Function afInsSyokuzai() 
'*  版数　　　: 001
'*  機能概要　: 食材データ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
    Dim aplngIdx            'ループカウンタ
    Dim apblnWork           'ワーク 
    Dim apstrFieldNM
    Dim apstrYM
    
    afInsSyokuzai = false
	    
    agstrsql = "INSERT INTO SVG_食材ﾛｽ分析表 ("
    agstrSQL = agstrSQL & "     企業CD"
    agstrSQL = agstrSQL & "    ,SESSIONID"
    agstrSQL = agstrSQL & "    ,作成日時"
    agstrSQL = agstrSQL & "    ,企業CDL"
    agstrSQL = agstrSQL & "    ,年月"
    agstrSQL = agstrSQL & "    ,店舗CD"
    agstrSQL = agstrSQL & "    ,店舗名称"
    agstrSQL = agstrSQL & "    ,部門CD"
    agstrSQL = agstrSQL & "    ,部門名称"
	agstrSQL = agstrSQL & "    ,大分類CD"
	agstrSQL = agstrSQL & "    ,大分類名称"
	agstrSQL = agstrSQL & "    ,中分類CD"
	agstrSQL = agstrSQL & "    ,中分類名称"
	agstrSQL = agstrSQL & "    ,食材CD"
	agstrSQL = agstrSQL & "    ,食材名称"
	agstrSQL = agstrSQL & "    ,処理区分"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰ名称"
	agstrSQL = agstrSQL & "    ,廃棄区分"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由CD"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由名称"
	agstrSQL = agstrSQL & "    ,単位"
	agstrSQL = agstrSQL & "    ,売上出庫数"
	agstrSQL = agstrSQL & "    ,廃棄出庫数"
	agstrSQL = agstrSQL & "    ,入力出庫数"
	agstrSQL = agstrSQL & "    ,売上数量"
	agstrSQL = agstrSQL & "    ,実棚出庫数"
	agstrSQL = agstrSQL & "    ,出庫差異数 "
	agstrSQL = agstrSQL & "    ,生産出庫数"
	agstrSQL = agstrSQL & "    ,ﾛｽ管理対象区分"
	agstrSQL = agstrSQL & " )"
		
    If apintFlg = 0 then
		If agintKeisanKbn = "0" then
			apstrFieldNM = "当月末最終仕入出庫単価"
		Else
			apstrFieldNM = "当月末月別総平均単価"
		End If

		agstrSQl = agstrSQL & " SELECT"
		agstrSQl = agstrSQL & "        TableAAA.企業CD"
		agstrSQl = agstrSQL & "       ,'" & agstrSessionID & "'"
		agstrSQl = agstrSQL & "       ,'" & agstrSysDate & "'"
		agstrSQL = agstrSQL & "       ,'0' AS 企業CDL "
		agstrSQl = agstrSQL & "       ,'" & agstrHeader & "' AS 年月 "
		agstrSQL = agstrSQL & "       ,TableAAA.店舗CD"
		agstrSQl = agstrSQL & "       ,TableAAA.店舗名称"
		agstrSQl = agstrSQL & "       ,TableAAA.部門CD"
		agstrSQl = agstrSQL & "       ,TableAAA.部門名称"
		agstrSQL = agstrSQL & "       ,TableAAA.大分類CD"
		agstrSQl = agstrSQL & "       ,TableAAA.大分類名称"
		agstrSQl = agstrSQL & "       ,TableAAA.中分類CD"
		agstrSQl = agstrSQL & "       ,TableAAA.中分類名称"
		agstrSQL = agstrSQL & "       ,TableAAA.企業食材CD"
		agstrSQl = agstrSQL & "       ,TableAAA.企業食材名称"
		agstrSQl = agstrSQL & "       ,0"
		agstrSQl = agstrSQL & "       ,'0'"
		agstrSQl = agstrSQL & "       ,''"
		agstrSQl = agstrSQL & "       ,0"
		agstrSQl = agstrSQL & "       ,0"
		agstrSQl = agstrSQL & "       ,''"
		agstrSQL = agstrSQL & "       ,M_単位.単位名称"
		agstrSQl = agstrSQL & "       ,TableAAA.売上出庫数"
		agstrSQl = agstrSQL & "       ,TableAAA.廃棄出庫数"
		agstrSQl = agstrSQL & "       ,TableAAA.入力出庫数"
		agstrSQl = agstrSQL & "       ,0"

		'実棚出庫数,出庫差異数
		agstrSQL = agstrSQL & "       ,TableAAA.実棚出庫数"
		agstrSQl = agstrSQL & "       ,TableAAA.出庫差異数"

		agstrSQl = agstrSQL & "       ,TableAAA.生産出庫数"
		agstrSQl = agstrSQL & "       ,TableAAA.ﾛｽ管理対象区分"

		agstrSQL = agstrSQL & " FROM M_単位 RIGHT JOIN "
		agstrSQL = agstrSQL & "             (SELECT "
		agstrSQl = agstrSQL & "                      G_在庫履歴F.企業CD"
		agstrSQl = agstrSQL & "                    ,VM_企業店舗食材.企業名称"
		agstrSQL = agstrSQL & "                    ,G_在庫履歴F.店舗CD"
		agstrSQl = agstrSQL & "                    ,VM_企業店舗食材.店舗名称"

		If agintKensakuJyouken = 1 Then
			agstrSQL = agstrSQL & ",CASE WHEN G_在庫履歴F.部門CD = 0 THEN 0        ELSE G_在庫履歴F.部門CD END AS 部門CD"
			agstrSQL = agstrSQL & ",CASE WHEN G_在庫履歴F.部門CD = 0 THEN '未設定' ELSE M_部門.部門名称    END AS 部門名称"
		Else
			agstrSQL = agstrSQL & ",0 AS 部門CD"
			agstrSQl = agstrSQL & ",'aaa' AS 部門名称"
		End If

		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
		agstrSQL = agstrSQL & ",G_在庫履歴F.企業食材CD"
		agstrSQl = agstrSQL & ",VM_企業店舗食材.企業食材名称"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) AS 売上出庫数"
		agstrSQl = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数 * G_在庫履歴F." & apstrFieldNM & ") AS 売上出庫金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月入力出庫数) AS 入力出庫数"
		agstrSQl = agstrSQL & ",SUM(G_在庫履歴F.当月入力出庫数 * G_在庫履歴F." & apstrFieldNM & ") AS 出庫入力金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) AS 廃棄出庫数"
		agstrSQl = agstrSQL & ",SUM((G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) * G_在庫履歴F." & apstrFieldNM & ") AS 廃棄入力金額"
		'半製品の場合を考慮
		'agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
		agstrSQL = agstrSQL & "CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"
	
		'実棚出庫数,出庫差異数
		agstrSQL = agstrSQL & ",  SUM(G_在庫履歴F.当月売上出庫数) "
		agstrSQl = agstrSQL & " + SUM(G_在庫履歴F.当月入力出庫数) "
		agstrSQl = agstrSQL & " + SUM(G_在庫履歴F.当月食材廃棄数) "
		agstrSQl = agstrSQL & " + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) "
		agstrSQl = agstrSQL & " + SUM(G_在庫履歴F.当月生産出庫数) "
		agstrSQl = agstrSQL & " + SUM(G_在庫履歴F.当月棚卸出庫数) AS 実棚出庫数"
		'出庫差異の考え方を変更!!
		'agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月棚卸出庫数) AS 出庫差異数"
		agstrSQL = agstrSQL & ", CASE WHEN ISNULL(MAX(M_企業食材.ロス管理対象区分),1) = 1 THEN SUM(G_在庫履歴F.当月棚卸出庫数 + G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数)"
		agstrSQL = agstrSQL & " ELSE SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) END AS 出庫差異数"

		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月生産出庫数) AS 生産出庫数"
		agstrSQL = agstrSQL & ",ISNULL(MAX(M_企業食材.ロス管理対象区分),1) AS ﾛｽ管理対象区分"


		agstrSQL = agstrSQL & " FROM G_在庫履歴F "
		If agintKensakuJyouken = 1 Then
			agstrSQL = agstrSQL & " LEFT JOIN M_部門 ON "
			agstrSQL = agstrSQL & "     G_在庫履歴F.企業CD = M_部門.企業CD "
			agstrSQL = agstrSQL & " AND G_在庫履歴F.店舗CD = M_部門.店舗CD "
			agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD = M_部門.部門CD "
		End If

		agstrSQL = agstrSQL & " INNER JOIN VM_企業店舗食材"
		agstrSQL = agstrSQL & "  LEFT JOIN M_大分類 ON "
		agstrSQL = agstrSQL & "       VM_企業店舗食材.企業CD   = M_大分類.企業CD "
		agstrSQL = agstrSQL & "   AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		agstrSQL = agstrSQL & "  LEFT JOIN M_中分類 ON "
		agstrSQL = agstrSQL & "       VM_企業店舗食材.企業CD   = M_中分類.企業CD "
		agstrSQL = agstrSQL & "   AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
		agstrSQL = agstrSQL & "   AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON "
		agstrSQL = agstrSQL & "       G_在庫履歴F.企業CD       = VM_企業店舗食材.企業CD "
		agstrSQL = agstrSQL & "   AND G_在庫履歴F.店舗CD       = VM_企業店舗食材.店舗CD "
		agstrSQL = agstrSQL & "   AND G_在庫履歴F.企業食材CD   = VM_企業店舗食材.企業食材CD "

		agstrSQL = agstrSQL & "  LEFT JOIN M_企業食材 ON "
		agstrSQL = agstrSQL & "            M_企業食材.企業CD     = G_在庫履歴F.企業CD "
		agstrSQL = agstrSQL & "        AND M_企業食材.企業食材CD = G_在庫履歴F.企業食材CD "

		agstrSQL = agstrSQL & " WHERE 1 = 1 "
			
		Select Case agstrProcID
		Case "0"		'通常機能
			agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & agintLogonKigyoCd
			agstrSQL = agstrSQL & " AND G_在庫履歴F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1","2"	'ｼﾞｰ/ｻﾞｰ機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND  RIGHT('0000000'+ CONVERT(VARCHAR,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & "    + RIGHT('000'+ CONVERT(VARCHAR,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"		'SVR機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND  RIGHT('0000000'+ CONVERT(VARCHAR,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & "    + RIGHT('000'+ CONVERT(VARCHAR,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		End Select
		
        '部門コード
        If aglngBumonCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD =" & aglngBumonCd
        else
			agstrSQL = agstrSQL & " AND G_在庫履歴F.部門CD >= 0"
        End If
        '大分類コード
        If aglngDaiBunruiCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD = " & aglngDaiBunruiCd
        End If
        '中分類コード
        If aglngTyuuBunruiCd <> "NOSELECT" then
            agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD = " & aglngTyuuBunruiCd
        End If
        '年月
        If agstrNengetu <> "" then
            agstrSQL = agstrSQL & " AND G_在庫履歴F.年月 = '" & agstrNengetu & "' "
        End If
        '半製品は表示対象外とする ←半製品もﾛｽ管理対象であれば出す
        'agstrSQL = agstrSQL & " AND VM_企業店舗食材.半製品区分 = 0"
        '管理対象外の食材は含まない ↓最後のwhere句に移動
 		'agstrSQL = agstrSQL & " AND M_企業食材.ロス管理対象区分 <> 0 "

        'グループ集計--------------------------------
        agstrSQl = agstrSQL & " GROUP BY G_在庫履歴F.企業CD"
        agstrSQl = agstrSQL & "         ,VM_企業店舗食材.企業名称"
        agstrSQl = agstrSQL & "         ,G_在庫履歴F.店舗CD"
        agstrSQl = agstrSQL & "         ,VM_企業店舗食材.店舗名称"

        If agintKensakuJyouken = 1 Then
			agstrSQl = agstrSQL & ",G_在庫履歴F.部門CD"
			agstrSQl = agstrSQL & ",M_部門.部門名称"
        End If
        
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.大分類CD"
        agstrSQl = agstrSQL & " ,M_大分類.大分類名称"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.中分類CD"
        agstrSQl = agstrSQL & " ,M_中分類.中分類名称"
        agstrSQl = agstrSQL & " ,G_在庫履歴F.企業食材CD"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.企業食材名称"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.新仕入先開始日"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.新単価単位"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.単価単位"
        agstrSQl = agstrSQL & " ,VM_企業店舗食材.半製品区分,M_企業食材.本部在庫単位"
        '-------------------------------------------
        agstrSQl = agstrSQL & ") AS TableAAA on"
        agstrSQl = agstrSQL & "     TableAAA.単価単位 = M_単位.単位CD "
		'棚ロスありきの考えを変更
		'agstrSQl = agstrSQL & " WHERE TableAAA.実棚出庫数 <> 0"
		'agstrSQl = agstrSQL & "   AND TableAAA.出庫差異数 <> 0 "
		agstrSQl = agstrSQL & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄出庫数 <> 0) "
		agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫数 <> 0 AND TableAAA.出庫差異数 <> 0) OR (TableAAA.廃棄出庫数 <> 0))) "

    Else
		for aplngIdx = 0 To 1
			Select Case  agintNengetuFlg 
			Case 1 '締年月の翌月指定時
				apstrFieldNM = "当月"
			Case 2 '締年月の翌々月指定時
				apstrFieldNM = "翌月"
			Case 3 '締年月未指定時
				If aplngIdx = 0 then
					apstrFieldNM = "当月"
					apstrYM = format(agstrNengetu,"yyyy/mm")
					agstrSQl = agstrSQL & " SELECT "
					agstrSQl = agstrSQL & "        企業CD"
					agstrSQl = agstrSQL & "       ,SESSIONID"
					agstrSQl = agstrSQL & "       ,作成日付"
					agstrSQL = agstrSQL & "       ,'0' AS 企業CDL "
					agstrSQl = agstrSQL & "       ,'" & agstrHeader & "' AS 年月 "
					agstrSQL = agstrSQL & "       ,店舗CD"
					agstrSQl = agstrSQL & "       ,店舗名称"
					If agintKensakuJyouken = 1 then
						agstrSQl = agstrSQL & ",部門CD"
						agstrSQl = agstrSQL & ",部門名称"
					Else
						agstrSQL = agstrSQL & ",0 AS 部門CD"
						agstrSQl = agstrSQL & ",'aaa' AS 部門名称"
					End If
					agstrSQl = agstrSQL & "       ,大分類CD"
					agstrSQl = agstrSQL & "       ,大分類名称"
					agstrSQl = agstrSQL & "       ,中分類CD"
					agstrSQl = agstrSQL & "       ,中分類名称"
					agstrSQl = agstrSQL & "       ,企業食材CD"
					agstrSQl = agstrSQL & "       ,企業食材名称"
					agstrSQl = agstrSQL & "       ,処理区分"
					agstrSQl = agstrSQL & "       ,ﾒﾆｭｰCD"
					agstrSQl = agstrSQL & "       ,ﾒﾆｭｰ名称"
					agstrSQl = agstrSQL & "       ,廃棄区分"
					agstrSQl = agstrSQL & "       ,ﾛｽ理由CD"
					agstrSQl = agstrSQL & "       ,ﾛｽ理由名称"
					agstrSQl = agstrSQL & "       ,単位名称"
					agstrSQl = agstrSQL & "       ,SUM(売上出庫数) AS 売上出庫数"
					agstrSQl = agstrSQL & "       ,SUM(廃棄出庫数) AS 廃棄出庫数"
					agstrSQl = agstrSQL & "       ,SUM(入力出庫数) AS 入力出庫数"
					agstrSQl = agstrSQL & "       ,SUM(売上数量)   AS 売上数量"

					'実棚出庫数,出庫差異数
					agstrSQl = agstrSQL & ",SUM(実棚出庫数) AS 実棚出庫数"
					agstrSQl = agstrSQL & ",SUM(出庫差異数) AS 出庫差異数"

					agstrSQl = agstrSQL & ",SUM(生産出庫数) AS 生産出庫数"
					agstrSQl = agstrSQL & ",MAX(ﾛｽ管理対象区分) AS ﾛｽ管理対象区分"

					agstrSQl = agstrSQL & " FROM ("
				Else
					apstrFieldNM = "翌月"
					apstrYM = format(dateadd("m",-1,agstrNengetu),"yyyy/mm")
					agstrSQl = agstrSQl & " UNION "
				End If
			End Select
			agstrSQl = agstrSQL & " SELECT "
			agstrSQl = agstrSQL & "        TableAAA.企業CD"
			agstrSQl = agstrSQL & "       ,'" & agstrSessionID & "' AS SESSIONID"
			agstrSQl = agstrSQL & "       ,'" & agstrSysDate & "'   AS 作成日付"
			agstrSQL = agstrSQL & "       ,'0' AS 企業CDL "
			agstrSQl = agstrSQL & "       ,'" & agstrHeader & "' AS 年月 "
			agstrSQL = agstrSQL & "       ,TableAAA.店舗CD"
			agstrSQl = agstrSQL & "       ,TableAAA.店舗名称"
			agstrSQl = agstrSQL & "       ,TableAAA.部門CD"
			agstrSQl = agstrSQL & "       ,TableAAA.部門名称"
			agstrSQL = agstrSQL & "       ,TableAAA.大分類CD"
			agstrSQl = agstrSQL & "       ,TableAAA.大分類名称"
			agstrSQl = agstrSQL & "       ,TableAAA.中分類CD"
			agstrSQl = agstrSQL & "       ,TableAAA.中分類名称"
			agstrSQL = agstrSQL & "       ,TableAAA.企業食材CD"
			agstrSQl = agstrSQL & "       ,TableAAA.企業食材名称,0 AS 処理区分"
			agstrSQl = agstrSQL & "       ,'0' AS ﾒﾆｭｰCD"
			agstrSQl = agstrSQL & "       ,''  AS ﾒﾆｭｰ名称"
			agstrSQl = agstrSQL & "       ,0   AS 廃棄区分"
			agstrSQl = agstrSQL & "       ,0   AS ﾛｽ理由CD"
			agstrSQl = agstrSQL & "       ,''  AS ﾛｽ理由名称"
			agstrSQL = agstrSQL & "       ,M_単位.単位名称"
			agstrSQl = agstrSQL & "       ,TableAAA.売上出庫数 AS 売上出庫数"
			agstrSQL = agstrSQL & "       ,TableAAA.廃棄出庫数 AS 廃棄出庫数"
			agstrSQl = agstrSQL & "       ,TableAAA.入力出庫数 AS 入力出庫数"
			agstrSQl = agstrSQL & "       ,0 AS 売上数量"
			
			'実棚出庫数,出庫差異数
			agstrSQL = agstrSQL & ",TableAAA.実棚出庫数 AS 実棚出庫数"
			agstrSQl = agstrSQL & ",TableAAA.出庫差異数 AS 出庫差異数"

			'生産出庫数,ﾛｽ管理対象区分
			agstrSQL = agstrSQL & ",TableAAA.生産出庫数 AS 生産出庫数"
			agstrSQl = agstrSQL & ",TableAAA.ﾛｽ管理対象区分 AS ﾛｽ管理対象区分"

			agstrSQL = agstrSQL & " FROM M_単位 RIGHT JOIN "
			agstrSQL = agstrSQL & "             (SELECT "
			agstrSQl = agstrSQL & "                     G_在庫F.企業CD"
			agstrSQl = agstrSQL & "                    ,VM_企業店舗食材.企業名称"
			agstrSQL = agstrSQL & "                    ,G_在庫F.店舗CD"
			agstrSQl = agstrSQL & "                    ,VM_企業店舗食材.店舗名称"

			If agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & ",CASE WHEN G_在庫F.部門CD = 0 THEN 0        ELSE G_在庫F.部門CD  END AS 部門CD"
				agstrSQL = agstrSQL & ",CASE WHEN G_在庫F.部門CD = 0 THEN '未設定' ELSE M_部門.部門名称 END AS 部門名称"
			Else
				agstrSQL = agstrSQL & ",0 AS 部門CD"
				agstrSQL = agstrSQL & ",'aaa' AS 部門名称"
			End If

			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.大分類CD END AS 大分類CD" 
			agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称      IS NULL THEN '未設定' ELSE M_大分類.大分類名称      END AS 大分類名称"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0        ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称      IS NULL THEN '未設定' ELSE M_中分類.中分類名称      END AS 中分類名称"
			agstrSQL = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) AS 売上出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫数) AS 入力出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) AS 廃棄出庫数"
			'半製品の場合を考慮
			'agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.半製品区分=1 THEN M_企業食材.本部在庫単位 ELSE ("
			agstrSQL = agstrSQL & "CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) END AS 単価単位"
			
			'実棚出庫数,出庫差異数
			agstrSQL = agstrSQL & ",  SUM(G_在庫F." & apstrFieldNM & "売上出庫数) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "生産出庫数) "
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 実棚出庫数"
			'出庫差異の考え方を変更!!
			'agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) AS 出庫差異数"
			agstrSQL = agstrSQL & ", CASE WHEN ISNULL(MAX(M_企業食材.ロス管理対象区分),1) = 1 THEN"
			agstrSQL = agstrSQL & " SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数 + G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			agstrSQL = agstrSQL & " ELSE SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数)"
			agstrSQL = agstrSQL & " END AS 出庫差異数"

			Select Case agintNengetuFlg
			Case 1		'当月			
				agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫数)" 
			Case 2		'翌月
				agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫数)"
			Case 3		'締年月なし
				If aplngIdx = 0 then	'当月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.当月生産出庫数)" 
				Else					'翌月
					agstrSQL = agstrSQL & ",SUM(G_在庫F.翌月生産出庫数)"
				End If				
			End Select
			agstrSQL = agstrSQL & " AS 生産出庫数"

			agstrSQL = agstrSQL & ",ISNULL(MAX(M_企業食材.ロス管理対象区分),1) AS ﾛｽ管理対象区分"
			
			agstrSQL = agstrSQL & " FROM G_在庫F "

			If agintKensakuJyouken = 1 Then
				agstrSQL = agstrSQL & " LEFT JOIN M_部門 ON "
				agstrSQL = agstrSQL & "               G_在庫F.企業CD = M_部門.企業CD "
				agstrSQL = agstrSQL & "           AND G_在庫F.店舗CD = M_部門.店舗CD "
				agstrSQL = agstrSQL & "           AND G_在庫F.部門CD = M_部門.部門CD "
			End If

			agstrSQL = agstrSQL & " INNER JOIN VM_企業店舗食材 "
			agstrSQL = agstrSQL & "  LEFT JOIN M_大分類 ON "
			agstrSQL = agstrSQL & "                VM_企業店舗食材.企業CD = M_大分類.企業CD "
			agstrSQL = agstrSQL & "            AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			agstrSQL = agstrSQL & "  LEFT JOIN M_中分類 ON "
			agstrSQL = agstrSQL & "                VM_企業店舗食材.企業CD = M_中分類.企業CD "
			agstrSQL = agstrSQL & "            AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
			agstrSQL = agstrSQL & "            AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD ON "
			agstrSQL = agstrSQL & "                G_在庫F.企業CD = VM_企業店舗食材.企業CD "
			agstrSQL = agstrSQL & "            AND G_在庫F.店舗CD = VM_企業店舗食材.店舗CD "
			agstrSQL = agstrSQL & "            AND G_在庫F.企業食材CD = VM_企業店舗食材.企業食材CD "

			agstrSQL = agstrSQL & " LEFT JOIN M_企業食材 ON "
			agstrSQL = agstrSQL & "           M_企業食材.企業CD     = G_在庫F.企業CD "
			agstrSQL = agstrSQL & "       AND M_企業食材.企業食材CD = G_在庫F.企業食材CD "

			agstrSQL = agstrSQL & " WHERE 1 = 1 "
			
			Select Case agstrProcID
			Case "0"	'通常機能
				agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & agintLogonKigyoCd
				agstrSQL = agstrSQL & " AND G_在庫F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
			Case "1"	'ｼﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND   RIGHT('0000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "2"	'ｻﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND   RIGHT('0000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "3"	'SVR機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND   RIGHT('0000000'+ CONVERT(VARCHAR,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & "     + RIGHT('000'+ CONVERT(VARCHAR,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			End Select
			
			'部門コード
			If aglngBumonCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND G_在庫F.部門CD = " & aglngBumonCd
			Else
				agstrSQL = agstrSQL & " AND G_在庫F.部門CD >= 0"
			End If
			'大分類コード
			If aglngDaiBunruiCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.大分類CD = " & aglngDaiBunruiCd
			End If
			'中分類コード
			If aglngTyuuBunruiCd <> "NOSELECT" then
			    agstrSQL = agstrSQL & " AND VM_企業店舗食材.中分類CD = " & aglngTyuuBunruiCd
			End If
			'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合
			If agintNengetuFlg = 3 then
				agstrSQL = agstrSQL & " AND G_在庫F.年月 = '" & apstrYM & "'"
			End If
	        '半製品は表示対象外とする ←半製品もﾛｽ管理対象であれば出す
			'agstrSQL = agstrSQL & " AND VM_企業店舗食材.半製品区分 = 0"
			'管理対象外の食材は含まない ↓最後のwhere句に移動
 			'agstrSQL = agstrSQL & " AND M_企業食材.ロス管理対象区分 <> 0 "

			'グループ集計--------------------------------
			agstrSQL = agstrSQL & " GROUP BY "
			agstrSQL = agstrSQL & "          G_在庫F.企業CD"
			agstrSQL = agstrSQL & "         ,VM_企業店舗食材.企業名称"
			agstrSQL = agstrSQL & "         ,G_在庫F.店舗CD"
			agstrSQL = agstrSQL & "         ,VM_企業店舗食材.店舗名称"
			If agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & ",G_在庫F.部門CD"
				agstrSQL = agstrSQL & ",M_部門.部門名称"
			End If
			agstrSQL = agstrSQL & ",VM_企業店舗食材.大分類CD"
			agstrSQL = agstrSQL & ",M_大分類.大分類名称"
			agstrSQL = agstrSQL & ",VM_企業店舗食材.中分類CD"
			agstrSQL = agstrSQL & ",M_中分類.中分類名称"
			agstrSQL = agstrSQL & ",G_在庫F.企業食材CD"
			agstrSQL = agstrSQL & ",VM_企業店舗食材.企業食材名称"
			agstrSQL = agstrSQL & ",VM_企業店舗食材.新仕入先開始日"
			agstrSQL = agstrSQL & ",VM_企業店舗食材.新単価単位"
			agstrSQL = agstrSQL & ",VM_企業店舗食材.単価単位"
            agstrSQl = agstrSQL & ",VM_企業店舗食材.半製品区分,M_企業食材.本部在庫単位"
			'-------------------------------------------

			agstrSQL = agstrSQL & ") AS TableAAA ON"
			agstrSQL = agstrSQL & "     TableAAA.単価単位 = M_単位.単位CD "
			'棚ロスありきの考えを変更
			'agstrSQL = agstrSQL & " WHERE TableAAA.実棚出庫数 <> 0 "
			'agstrSQL = agstrSQL & "   AND TableAAA.出庫差異数 <> 0 "
			agstrSQl = agstrSQL & " WHERE (TableAAA.ﾛｽ管理対象区分 = 2 AND TableAAA.廃棄出庫数 <> 0) "
			agstrSQl = agstrSQL & "    OR (TableAAA.ﾛｽ管理対象区分=1 AND ((TableAAA.実棚出庫数 <> 0 AND TableAAA.出庫差異数 <> 0) OR (TableAAA.廃棄出庫数 <> 0))) "

			If agintNengetuFlg <> 3 Then 
				Exit for
			Else
				If aplngIdx = 1 Then
					agstrSQl = agstrSQL & " ) AS Tablebbb "
					'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合のグループ集計--------------------------------
					agstrSQL = agstrSQL & " GROUP BY "
					agstrSQL = agstrSQL & "          企業CD"
					agstrSQL = agstrSQL & "         ,店舗CD"
					agstrSQL = agstrSQL & "         ,店舗名称"
					agstrSQL = agstrSQL & "         ,SESSIONID"
					agstrSQL = agstrSQL & "         ,作成日付"
					If agintKensakuJyouken = 1 then
						agstrSQL = agstrSQL & ",部門CD"
						agstrSQL = agstrSQL & ",部門名称"
					End If
					agstrSQL = agstrSQL & ",大分類CD"
					agstrSQL = agstrSQL & ",大分類名称"
					agstrSQL = agstrSQL & ",中分類CD"
					agstrSQL = agstrSQL & ",中分類名称"
					agstrSQL = agstrSQL & ",廃棄区分"
					agstrSQL = agstrSQL & ",ﾛｽ理由CD"
					agstrSQL = agstrSQL & ",ﾛｽ理由名称"
					agstrSQL = agstrSQL & ",企業食材CD"
					agstrSQL = agstrSQL & ",企業食材名称"
					agstrSQL = agstrSQL & ",単位名称"
					agstrSQL = agstrSQL & ",処理区分"
					agstrSQL = agstrSQL & ",ﾒﾆｭｰCD"
					agstrSQL = agstrSQL & ",ﾒﾆｭｰ名称"
					'-------------------------------------------
				End If
			End If
	    Next
    End If
    
	Select Case cfExecSql(agstrSql)
	Case false
		Call csOutputLogTxt(err.number, "afInsSyokuzai(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		Exit Function
	End Select

	afInsSyokuzai = true
	
End Function

Function afInsMenu()
'************************************************************************
'*  関数名　　: Function afInsMenu() 
'*  版数　　　: 001
'*  機能概要　: メニューデータ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	afInsMenu = false
	
    agstrsql = "INSERT INTO SVG_食材ﾛｽ分析表 ("
    agstrSQL = agstrSQL & "     企業CD"
    agstrSQL = agstrSQL & "    ,SESSIONID"
    agstrSQL = agstrSQL & "    ,作成日時"
    agstrSQL = agstrSQL & "    ,企業CDL"
    agstrSQL = agstrSQL & "    ,年月"
    agstrSQL = agstrSQL & "    ,店舗CD"
    agstrSQL = agstrSQL & "    ,店舗名称"
    agstrSQL = agstrSQL & "    ,部門CD"
    agstrSQL = agstrSQL & "    ,部門名称"
	agstrSQL = agstrSQL & "    ,大分類CD"
	agstrSQL = agstrSQL & "    ,大分類名称"
	agstrSQL = agstrSQL & "    ,中分類CD"
	agstrSQL = agstrSQL & "    ,中分類名称"
	agstrSQL = agstrSQL & "    ,食材CD"
	agstrSQL = agstrSQL & "    ,食材名称"
	agstrSQL = agstrSQL & "    ,処理区分"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰ名称"
	agstrSQL = agstrSQL & "    ,廃棄区分"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由CD"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由名称"
	agstrSQL = agstrSQL & "    ,単位"
	agstrSQL = agstrSQL & "    ,売上出庫数"
	agstrSQL = agstrSQL & "    ,廃棄出庫数"
	agstrSQL = agstrSQL & "    ,入力出庫数"
	agstrSQL = agstrSQL & "    ,売上数量 "
	agstrSQL = agstrSQL & "    ,生産出庫数 "
	agstrSQL = agstrSQL & "    ,ﾛｽ管理対象区分 "
	agstrSQL = agstrSQL & " )"

	agstrSQL = agstrSQL & " SELECT "
	agstrSQL = agstrSQL & "        G_出庫F.企業CD"
	agstrSQL = agstrSQL & "       ,'" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "       ,'" & agstrSysDate & "'"
	agstrSQL = agstrSQL & "       ,'0'"
	agstrSQL = agstrSQL & "       ,'" & agstrHeader & "'"
	agstrSQL = agstrSQL & "       ,G_出庫F.店舗CD"
	agstrSQL = agstrSQL & "       ,SVG_食材ﾛｽ分析表.店舗名称"

	If agintKensakuJyouken = 1 Then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD"
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門名称"
	Else
		agstrSQL = agstrSQL & ",0"
		agstrSQL = agstrSQL & ",'aaa'"
	End If

	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",1"
	agstrSQL = agstrSQL & ",CASE WHEN G_出庫F.ﾒﾆｭｰCD IS NULL THEN '0' ELSE G_出庫F.ﾒﾆｭｰCD END AS ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",''"
	agstrSQL = agstrSQL & ",''"
	agstrSQL = agstrSQL & ",SUM(G_出庫F.出庫数量)"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",M_企業食材.ロス管理対象区分"

	agstrSQL = agstrSQL & " FROM G_出庫F "
	agstrSQL = agstrSQL & " LEFT JOIN SVG_食材ﾛｽ分析表 ON "
	agstrSQL = agstrSQL & "               G_出庫F.企業CD     = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & "           AND G_出庫F.店舗CD     = SVG_食材ﾛｽ分析表.店舗CD "
	agstrSQL = agstrSQL & "           AND G_出庫F.企業食材CD = SVG_食材ﾛｽ分析表.食材CD "

	If agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & " AND G_出庫F.部門CD = SVG_食材ﾛｽ分析表.部門CD "
	End If

	agstrSQL = agstrSQL & "  LEFT JOIN M_店舗ﾒﾆｭｰ ON "
	agstrSQL = agstrSQL & "                G_出庫F.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
	agstrSQL = agstrSQL & "            AND G_出庫F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
	agstrSQL = agstrSQL & "            AND G_出庫F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	agstrSQL = agstrSQL & "  LEFT JOIN M_企業食材 ON "
	agstrSQL = agstrSQL & "            G_出庫F.企業CD     = M_企業食材.企業CD "
	agstrSQL = agstrSQL & "        AND G_出庫F.企業食材CD = M_企業食材.企業食材CD "

	agstrSQL = agstrSQL & " WHERE G_出庫F.企業CD   = " & aglngKigyoCd
	agstrSQL = agstrSQL & "   AND G_出庫F.出庫区分 = 0 "
	agstrSQL = agstrSQL & "   AND G_出庫F.出庫日   >= '" & agstrSyonichi & "'"
	agstrSQL = agstrSQL & "   AND G_出庫F.出庫日   <= '" & agstrGetumatu & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.作成日時 = '" & agstrSysDate & "'"
	
	agstrSQL = agstrSQL & " GROUP BY G_出庫F.企業CD "
	agstrSQL = agstrSQL & "         ,G_出庫F.店舗CD"
	agstrSQL = agstrSQL & "         ,SVG_食材ﾛｽ分析表.店舗名称"

	If agintKensakuJyouken = 1 Then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD"
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門名称"
	End If

	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",G_出庫F.ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	agstrSQL = agstrSQL & ",M_企業食材.ロス管理対象区分"
	
	Select Case cfExecSql(agstrSql)
	case false
		Call csOutputLogTxt(err.number, "afInsMenu(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		exit function
	end select
	
	afInsMenu = true
End Function

Function afUpdMenu()
'************************************************************************
'*  関数名　　: Function afUpdMenu() 
'*  版数　　　: 001
'*  機能概要　: メニューデータ更新
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

	afUpdMenu = false

	agstrSQL = "UPDATE SVG_食材ﾛｽ分析表 SET "
	agstrSQL = agstrSQL & "      売上数量 = AAA.数量の合計 "
	agstrSQL = agstrSQL & " FROM SVG_食材ﾛｽ分析表"
	agstrSQL = agstrSQL & " INNER JOIN ("
	agstrSQL = agstrSQL & " SELECT"
	agstrSQL = agstrSQL & "        A_月別ﾒﾆｭｰF.企業CD"
	agstrSQL = agstrSQL & "       ,A_月別ﾒﾆｭｰF.店舗CD"
	agstrSQL = agstrSQL & "       ,A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "       ,SUM( A_月別ﾒﾆｭｰF.数量 ) AS 数量の合計"
	agstrSQL = agstrSQL & "   FROM A_月別ﾒﾆｭｰF"
	agstrSQL = agstrSQL & "       WHERE A_月別ﾒﾆｭｰF.売上年月 = '" & agstrNengetu & "'"
	agstrSQL = agstrSQL & "         AND A_月別ﾒﾆｭｰF.企業CD = " & aglngKigyoCD
	agstrSQL = agstrSQL & "    GROUP BY "
	agstrSQL = agstrSQL & "             A_月別ﾒﾆｭｰF.企業CD"
	agstrSQL = agstrSQL & "            ,A_月別ﾒﾆｭｰF.店舗CD"
	agstrSQL = agstrSQL & "            ,A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD) as AAA "
	agstrSQL = agstrSQL & "          ON AAA.企業CD = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & "         AND AAA.店舗CD = SVG_食材ﾛｽ分析表.店舗CD "
	agstrSQL = agstrSQL & "         AND AAA.ﾒﾆｭｰCD = SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & " WHERE SVG_食材ﾛｽ分析表.企業CD    = " & aglngKigyoCD
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.作成日時  = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD    <> '0' "
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.処理区分  = 1 "
	
	Select Case cfExecSql(agstrSql)
	Case FALSE
		Call csOutputLogTxt(err.number, "afUpdMenu(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		Exit Function
	End Select
	
	afUpdMenu = true

End Function

Function afInsLoss()
'************************************************************************
'*  関数名　　: Function afInsLoss() 
'*  版数　　　: 001
'*  機能概要　: ロスデータ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	afInsLoss = false
	
	agstrsql = "INSERT INTO SVG_食材ﾛｽ分析表 ("
	agstrSQL = agstrSQL & "     企業CD"
	agstrSQL = agstrSQL & "    ,SESSIONID"
	agstrSQL = agstrSQL & "    ,作成日時"
	agstrSQL = agstrSQL & "    ,企業CDL"
	agstrSQL = agstrSQL & "    ,年月"
	agstrSQL = agstrSQL & "    ,店舗CD"
	agstrSQL = agstrSQL & "    ,店舗名称"
	agstrSQL = agstrSQL & "    ,部門CD"
	agstrSQL = agstrSQL & "    ,部門名称"
	agstrSQL = agstrSQL & "    ,大分類CD"
	agstrSQL = agstrSQL & "    ,大分類名称"
	agstrSQL = agstrSQL & "    ,中分類CD"
	agstrSQL = agstrSQL & "    ,中分類名称"
	agstrSQL = agstrSQL & "    ,食材CD"
	agstrSQL = agstrSQL & "    ,食材名称"
	agstrSQL = agstrSQL & "    ,処理区分"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "    ,ﾒﾆｭｰ名称"
	agstrSQL = agstrSQL & "    ,廃棄区分"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由CD"
	agstrSQL = agstrSQL & "    ,ﾛｽ理由名称"
	agstrSQL = agstrSQL & "    ,単位"
	agstrSQL = agstrSQL & "    ,売上出庫数"
	agstrSQL = agstrSQL & "    ,廃棄出庫数"
	agstrSQL = agstrSQL & "    ,入力出庫数"
	agstrSQL = agstrSQL & "    ,売上数量 "
	agstrSQL = agstrSQL & "    ,生産出庫数"
	agstrSQL = agstrSQL & "    ,ﾛｽ管理対象区分"
	agstrSQL = agstrSQL & "   )"
	agstrSQL = agstrSQL & " SELECT "
	agstrSQL = agstrSQL & "        SVG_食材ﾛｽ分析表.企業CD"
	agstrSQL = agstrSQL & "       ,'" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "       ,'" & agstrSysDate & "'"
	agstrSQL = agstrSQL & "       ,'0'"
	agstrSQL = agstrSQL & "       ,'" & agstrHeader & "'"
	agstrSQL = agstrSQL & "       ,G_食材廃棄F.店舗CD"
	agstrSQL = agstrSQL & "       ,SVG_食材ﾛｽ分析表.店舗名称"

	If agintKensakuJyouken = 1 Then
		agstrSQl = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD"
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門名称"
	Else
		agstrSQl = agstrSQL & ",0"
		agstrSQL = agstrSQL & ",'aaa'"
	End If

	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称"
	agstrSQL = agstrSQL & ",G_食材廃棄F.企業食材CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",2"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",M_廃棄理由.廃棄理由名称"
	agstrSQL = agstrSQL & ",G_食材廃棄F.廃棄区分"
	agstrSQL = agstrSQL & ",CASE WHEN G_食材廃棄F.廃棄理由CD IS NULL THEN 0 ELSE G_食材廃棄F.廃棄理由CD END AS 廃棄理由CD"
	agstrSQl = agstrSQL & ",M_廃棄理由.廃棄理由名称"
	agstrSQL = agstrSQL & ",''"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",SUM(G_食材廃棄F.廃棄数量)"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",0"
	agstrSQL = agstrSQL & ",M_企業食材.ロス管理対象区分"
	agstrSQL = agstrSQL & " FROM (      SELECT * FROM G_食材廃棄F WHERE 廃棄区分 = 1"
	agstrSQL = agstrSQL & "       UNION SELECT * FROM G_食材廃棄F WHERE 廃棄区分 = 0 AND ﾒﾆｭｰ区分 = 0"
	agstrSQL = agstrSQL & "       UNION SELECT ID"
	agstrSQL = agstrSQL & "                   ,企業CD"
	agstrSQL = agstrSQL & "                   ,店舗CD"
	agstrSQL = agstrSQL & "                   ,部門CD"
	agstrSQL = agstrSQL & "                   ,廃棄日"
	agstrSQL = agstrSQL & "                   ,1 AS 廃棄区分"
	agstrSQL = agstrSQL & "                   ,ﾒﾆｭｰ区分"
	agstrSQL = agstrSQL & "                   ,ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "                   ,企業食材CD"
	agstrSQL = agstrSQL & "                   ,廃棄理由CD"
	agstrSQL = agstrSQL & "                   ,廃棄数量"
	agstrSQL = agstrSQL & "                   ,廃棄金額"
	agstrSQL = agstrSQL & "                   ,廃棄単価"
	agstrSQL = agstrSQL & "                   ,ﾕｰｻﾞID"
	agstrSQL = agstrSQL & "                   ,更新日付"
	agstrSQL = agstrSQL & "               FROM G_食材廃棄F "
	agstrSQL = agstrSQL & "              WHERE 廃棄区分 = 0 "
	agstrSQL = agstrSQL & "               AND ﾒﾆｭｰ区分 = 1) AS G_食材廃棄F "
	agstrSQL = agstrSQL & " INNER JOIN M_廃棄理由 ON "
	agstrSQL = agstrSQL & "                G_食材廃棄F.企業CD = M_廃棄理由.企業CD"
	agstrSQL = agstrSQL & "            AND G_食材廃棄F.廃棄区分 = M_廃棄理由.廃棄区分"
	agstrSQL = agstrSQL & "            AND G_食材廃棄F.廃棄理由CD = M_廃棄理由.廃棄理由CD"
	agstrSQL = agstrSQL & "  LEFT JOIN SVG_食材ﾛｽ分析表 ON "
	agstrSQL = agstrSQL & "                G_食材廃棄F.企業CD = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & "            AND G_食材廃棄F.店舗CD = SVG_食材ﾛｽ分析表.店舗CD "

	If agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & " AND G_食材廃棄F.部門CD = SVG_食材ﾛｽ分析表.部門CD "
	End If

	agstrSQL = agstrSQL & "   AND G_食材廃棄F.企業食材CD = SVG_食材ﾛｽ分析表.食材CD "

	agstrSQL = agstrSQL & "  LEFT JOIN M_企業食材 ON "
	agstrSQL = agstrSQL & "            G_食材廃棄F.企業CD     = M_企業食材.企業CD "
	agstrSQL = agstrSQL & "        AND G_食材廃棄F.企業食材CD = M_企業食材.企業食材CD "

	agstrSQL = agstrSQL & " WHERE G_食材廃棄F.廃棄日 >= '" & agstrSyonichi & "'"
	agstrSQL = agstrSQL & "   AND G_食材廃棄F.廃棄日 <= '" & agstrGetumatu & "'"
	
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.企業CD = " & aglngKigyoCD
	
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & "   AND SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD = '0' "

	agstrSQL = agstrSQL & " GROUP BY SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & "         ,G_食材廃棄F.店舗CD"
	agstrSQL = agstrSQL & "         ,SVG_食材ﾛｽ分析表.店舗名称"

	If agintKensakuJyouken = 1 Then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD"
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門名称"
	End If

	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類名称"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称"
	agstrSQL = agstrSQL & ",G_食材廃棄F.企業食材CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",G_食材廃棄F.廃棄区分"
	agstrSQL = agstrSQL & ",G_食材廃棄F.廃棄理由CD"
	agstrSQL = agstrSQL & ",M_廃棄理由.廃棄理由名称"
	agstrSQL = agstrSQL & ",M_企業食材.ロス管理対象区分"
	
	Select Case cfExecSql(agstrSql)
	Case false
		Call csOutputLogTxt(err.number, "afInsLoss(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
		Exit Function
	End Select
	
	afInsLoss = true
	
End Function

Function afInsSougou()
'************************************************************************
'*  関数名　　: Function afInsSougou() 
'*  版数　　　: 001
'*  機能概要　: 総合計データ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/28 Ver 001 版数を001とする  by oisi
'************************************************************************
	afInsSougou = false
	
    '企業が1企業かつ、店舗別で店舗選択なし、または部門別で部門選択なしの場合は、総合計出力
	If UBound(agstrKigyoData) = 0 and ((agintKensakuJyouken = "0" and aglngTenpoCd = "NOSELECT") or (agintKensakuJyouken = "1" and aglngBumonCd = "NOSELECT")) then
	
		agstrsql = "INSERT INTO SVG_食材ﾛｽ分析表 ("
		agstrSQL = agstrSQL & "   SESSIONID"
		agstrSQL = agstrSQL & "  ,作成日時"
		agstrSQL = agstrSQL & "  ,企業CD"
		agstrSQL = agstrSQL & "  ,企業CDL"
		agstrSQL = agstrSQL & "  ,企業名称L"
		agstrSQL = agstrSQL & "  ,企業名称R"
		agstrSQL = agstrSQL & "  ,店舗CD"
		agstrSQL = agstrSQL & "  ,店舗名称"
		agstrSQL = agstrSQL & "  ,部門CD"
		agstrSQL = agstrSQL & "  ,部門名称"
		agstrSQL = agstrSQL & "  ,大分類CD"
		agstrSQL = agstrSQL & "  ,大分類名称"
		agstrSQL = agstrSQL & "  ,中分類CD"
		agstrSQL = agstrSQL & "  ,中分類名称"
		agstrSQL = agstrSQL & "  ,食材CD"
		agstrSQL = agstrSQL & "  ,食材名称"
		agstrSQL = agstrSQL & "  ,処理区分"
		agstrSQL = agstrSQL & "  ,ﾒﾆｭｰCD"
		agstrSQL = agstrSQL & "  ,ﾒﾆｭｰ名称"
		agstrSQL = agstrSQL & "  ,廃棄区分"
		agstrSQL = agstrSQL & "  ,ﾛｽ理由CD"
		agstrSQL = agstrSQL & "  ,ﾛｽ理由名称"
		agstrSQL = agstrSQL & "  ,単位"
		agstrSQL = agstrSQL & "  ,売上出庫数"
		agstrSQL = agstrSQL & "  ,廃棄出庫数"
		agstrSQL = agstrSQL & "  ,入力出庫数"
		agstrSQL = agstrSQL & "  ,実棚出庫数"
		agstrSQL = agstrSQL & "  ,出庫差異数"
		agstrSQL = agstrSQL & "  ,売上数量"
		agstrSQL = agstrSQL & "  ,年月 "
		agstrSQL = agstrSQL & "  ,生産出庫数 "
		agstrSQL = agstrSQL & "  ,ﾛｽ管理対象区分 "
		agstrSQL = agstrSQL & " )"
		'SQL文作成
		agstrSQL = agstrSQL & afCrtSQL(1)
		
		Select Case cfExecSql(agstrSql)
		case false
			Call csOutputLogTxt(err.number, "afInsSougou(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
			exit function
		end select
		
	End If
	
	afInsSougou = true
	
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: Function afUpdateWorkDataDisplayName() 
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
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVG_食材ﾛｽ分析表", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVG_食材ﾛｽ分析表"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVG_食材ﾛｽ分析表"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

Function afChkExist()
'************************************************************************
'*  関数名　　: Function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '戻り値            
	Dim apintFlg		'在庫or在庫履歴判断用フラグ
	Dim apTemp()
	
    afChkExist = false  
	
	'SQL文作成
	apstrSQL = afCrtSQL(0)
    
    Select Case cfMkArraySearchData(apstrSQL,apstrResutl,apTemp,True)
    case SQL_SUCCESS
        If apstrResutl = 0 then
		    Call asErrorHTML(1)
            exit function
        End If
    case SQL_DATA_NONE
		Call asErrorHTML(SQL_DATA_NONE)
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
        exit function
    end select
    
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
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim apstrSQL                'SQL
	
	agstrSQL = "SELECT 明細.*"
	agstrSQL = agstrSQL & "," & agintKensakuJyouken & " AS 検索条件"
	agstrSQL = agstrSQL & ",0 AS H処理区分"
	agstrSQL = agstrSQL & ",H単位"
	agstrSQL = agstrSQL & ",H売上出庫数"
	agstrSQL = agstrSQL & ",H廃棄出庫数"
	agstrSQL = agstrSQL & ",H入力出庫数"
	agstrSQL = agstrSQL & ",H実棚出庫数"
	agstrSQL = agstrSQL & ",H出庫差異数"
	agstrSQL = agstrSQL & ",H生産出庫数"
	agstrSQL = agstrSQL & " FROM SVG_食材ﾛｽ分析表 AS 明細"

	agstrSQL = agstrSQL & " LEFT JOIN ("
	agstrSQL = agstrSQL & "            SELECT *"
	agstrSQL = agstrSQL & "                  ,単位 AS H単位"
	agstrSQL = agstrSQL & "                  ,売上出庫数 AS H売上出庫数"
	agstrSQL = agstrSQL & "                  ,廃棄出庫数 AS H廃棄出庫数"
	agstrSQL = agstrSQL & "                  ,入力出庫数 AS H入力出庫数"
	agstrSQL = agstrSQL & "                  ,実棚出庫数 AS H実棚出庫数"
	agstrSQL = agstrSQL & "                  ,出庫差異数 AS H出庫差異数"
	agstrSQL = agstrSQL & "                  ,生産出庫数 AS H生産出庫数"
    agstrSQL = agstrSQL & "              FROM SVG_食材ﾛｽ分析表"

	agstrSQL = agstrSQL & "             WHERE SESSIONID = '" & agstrSessionID & "'" 
	agstrSQL = agstrSQL & "               AND 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & "               AND 処理区分 = 0"
	'抽出時のwhere句に移動
	'agstrSQL = agstrSQL & "               AND ("
	'agstrSQL = agstrSQL & "                       (ﾛｽ管理対象区分 = 1) "
	'agstrSQL = agstrSQL & "                    OR (ﾛｽ管理対象区分 = 2  AND  廃棄出庫数 > 0) "
	'agstrSQL = agstrSQL & "                   )"
	agstrSQL = agstrSQL & "           ) AS ヘッダ"

    agstrSQL = agstrSQL & "    ON 明細.SESSIONID = ヘッダ.SESSIONID"
    agstrSQL = agstrSQL & "   AND 明細.作成日時  = ヘッダ.作成日時"
    agstrSQL = agstrSQL & "   AND 明細.企業CD    = ヘッダ.企業CD"
    agstrSQL = agstrSQL & "   AND 明細.店舗CD    = ヘッダ.店舗CD"
    agstrSQL = agstrSQL & "   AND 明細.部門CD    = ヘッダ.部門CD"
    agstrSQL = agstrSQL & "   AND 明細.大分類CD  = ヘッダ.大分類CD"
    agstrSQL = agstrSQL & "   AND 明細.中分類CD  = ヘッダ.中分類CD"
    agstrSQL = agstrSQL & "   AND 明細.食材CD    = ヘッダ.食材CD"

	agstrSQL = agstrSQL & " WHERE 明細.SESSIONID = '" & agstrSessionID & "'" 
	agstrSQL = agstrSQL & "   AND 明細.作成日時  = '" & agstrSysDate & "'"
	'抽出時のwhere句に移動
	'agstrSQL = agstrSQL & "   AND ("
	'agstrSQL = agstrSQL & "           (明細.ﾛｽ管理対象区分 = 1) "
	'agstrSQL = agstrSQL & "        OR (明細.ﾛｽ管理対象区分 = 2  AND  明細.廃棄出庫数 > 0) "
	'agstrSQL = agstrSQL & "       )"

	agstrSQL = agstrSQL & " ORDER BY 明細.企業CD"
	agstrSQL = agstrSQL & "         ,明細.店舗CD"
	agstrSQL = agstrSQL & "         ,明細.部門CD"
	agstrSQL = agstrSQL & "         ,明細.大分類CD"
	agstrSQL = agstrSQL & "         ,明細.中分類CD"
	agstrSQL = agstrSQL & "         ,明細.食材CD"
	agstrSQL = agstrSQL & "         ,明細.処理区分"
	agstrSQL = agstrSQL & "         ,明細.ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & "         ,明細.廃棄区分"
	agstrSQL = agstrSQL & "         ,明細.ﾛｽ理由CD"
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tgr180.xml"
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
	
	If bRunSuccess then ' 成功
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
	
end sub

Function afCrtSQL(pGokeIflg)
'************************************************************************
'*  関数名　　: Function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
       
    If pGokeIflg = 0 then   
		agstrSQL = "SELECT * FROM SVG_食材ﾛｽ分析表"
		agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "'"
		'抽出時のwhere句に移動
		'agstrSQL = agstrSQL & " AND ("
		'agstrSQL = agstrSQL & "         (ﾛｽ管理対象区分 = 1) "
		'agstrSQL = agstrSQL & "      OR (ﾛｽ管理対象区分 = 2  AND  廃棄出庫数 > 0) "
		'agstrSQL = agstrSQL & "      "
		'agstrSQL = agstrSQL & "     )"

		If agintKensakuJyouken = 0 then
			agstrSQL = agstrSQL & " ORDER BY 企業CD"
			agstrSQL = agstrSQL & "         ,店舗CD"
			agstrSQL = agstrSQL & "         ,大分類CD"
			agstrSQL = agstrSQL & "         ,中分類CD"
			agstrSQL = agstrSQL & "         ,食材CD"
			agstrSQL = agstrSQL & "         ,処理区分"
			agstrSQL = agstrSQL & "         ,ﾒﾆｭｰCD"
			agstrSQL = agstrSQL & "         ,廃棄区分"
			agstrSQL = agstrSQL & "         ,ﾛｽ理由CD"
		else
			agstrSQL = agstrSQL & " ORDER BY 企業CD"
			agstrSQL = agstrSQL & "         ,店舗CD"
			agstrSQL = agstrSQL & "         ,部門CD"
			agstrSQL = agstrSQL & "         ,大分類CD"
			agstrSQL = agstrSQL & "         ,中分類CD"
			agstrSQL = agstrSQL & "         ,食材CD"
			agstrSQL = agstrSQL & "         ,処理区分"
			agstrSQL = agstrSQL & "         ,ﾒﾆｭｰCD"
			agstrSQL = agstrSQL & "         ,廃棄区分"
			agstrSQL = agstrSQL & "         ,ﾛｽ理由CD"
		End If

	    afCrtSQL = agstrSQL

	else
		agstrSQL_GK = "SELECT "
		agstrSQL_GK = agstrSQL_GK & " '" & agstrSessionID & "' AS SESSIONID"
		agstrSQL_GK = agstrSQL_GK & ",'" & agstrSysDate & "' AS 作成日時"
		agstrSQL_GK = agstrSQL_GK & ",'99999999' as 企業CD"
		agstrSQL_GK = agstrSQL_GK & ",企業CDL"
		agstrSQL_GK = agstrSQL_GK & ",企業名称L"
		agstrSQL_GK = agstrSQL_GK & ",企業名称R"

		If agintKensakuJyouken = "1" And aglngTenpoCd <> "NOSELECT"  And aglngBumonCd = "NOSELECT" Then
			agstrSQL_GK = agstrSQL_GK & ",店舗CD"
			agstrSQL_GK = agstrSQL_GK & ",店舗名称"
		Else
			agstrSQL_GK = agstrSQL_GK & ",'9999' AS 店舗CD"
			agstrSQL_GK = agstrSQL_GK & ",'' AS 店舗名称"
		End If
		
		agstrSQL_GK = agstrSQL_GK & ",'9999' AS 部門CD"
		agstrSQL_GK = agstrSQL_GK & ",'' AS 部門名称"
		agstrSQL_GK = agstrSQL_GK & ",大分類CD"
		agstrSQL_GK = agstrSQL_GK & ",大分類名称"
		agstrSQL_GK = agstrSQL_GK & ",中分類CD"
		agstrSQL_GK = agstrSQL_GK & ",中分類名称"
		agstrSQL_GK = agstrSQL_GK & ",食材CD"
		agstrSQL_GK = agstrSQL_GK & ",食材名称"
		agstrSQL_GK = agstrSQL_GK & ",処理区分"
		agstrSQL_GK = agstrSQL_GK & ",ﾒﾆｭｰCD"
		agstrSQL_GK = agstrSQL_GK & ",ﾒﾆｭｰ名称"
		agstrSQL_GK = agstrSQL_GK & ",廃棄区分"
		agstrSQL_GK = agstrSQL_GK & ",ﾛｽ理由CD"
		agstrSQL_GK = agstrSQL_GK & ",ﾛｽ理由名称"
		agstrSQL_GK = agstrSQL_GK & ",単位"
		agstrSQL_GK = agstrSQL_GK & ",SUM(売上出庫数) AS 売上出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(廃棄出庫数) AS 廃棄出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(入力出庫数) AS 入力出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(実棚出庫数) AS 実棚出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(出庫差異数) AS 出庫差異数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(売上数量) AS 売上数量"
		agstrSQL_GK = agstrSQL_GK & ",'" & agstrHeader & "' AS 年月"
		agstrSQL_GK = agstrSQL_GK & ",SUM(生産出庫数) AS 生産出庫数"
		agstrSQL_GK = agstrSQL_GK & ",MAX(ﾛｽ管理対象区分) AS ﾛｽ管理対象区分"
		agstrSQL_GK = agstrSQL_GK & "  FROM SVG_食材ﾛｽ分析表"
		agstrSQL_GK = agstrSQL_GK & " WHERE SESSIONID = '" & agstrSessionID & "' "
		agstrSQL_GK = agstrSQL_GK & "   AND 作成日時  = '" & agstrSysDate & "'"

		If agintKensakuJyouken <> 0 and aglngTenpoCd <> "NOSELECT" then
			agstrSQL_GK = agstrSQL_GK & " GROUP BY 企業CDL"
			agstrSQL_GK = agstrSQL_GK & "         ,企業名称L"
			agstrSQL_GK = agstrSQL_GK & "         ,企業名称R"
			agstrSQL_GK = agstrSQL_GK & "         ,店舗CD,店舗名称"
			agstrSQL_GK = agstrSQL_GK & "         ,大分類CD,大分類名称"
			agstrSQL_GK = agstrSQL_GK & "         ,中分類CD,中分類名称"
			agstrSQL_GK = agstrSQL_GK & "         ,食材CD,食材名称"
			agstrSQL_GK = agstrSQL_GK & "         ,処理区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰCD"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰ名称"
			agstrSQL_GK = agstrSQL_GK & "         ,廃棄区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由CD"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由名称"
			agstrSQL_GK = agstrSQL_GK & "         ,単位"
			agstrSQL_GK = agstrSQL_GK & " ORDER BY 企業CD"
			agstrSQL_GK = agstrSQL_GK & "         ,店舗CD"
			agstrSQL_GK = agstrSQL_GK & "         ,大分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,中分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,食材CD"
			agstrSQL_GK = agstrSQL_GK & "         ,処理区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰCD"
			agstrSQL_GK = agstrSQL_GK & "         ,廃棄区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由CD"
		else
			agstrSQL_GK = agstrSQL_GK & " GROUP BY 企業CDL"
			agstrSQL_GK = agstrSQL_GK & "         ,企業名称L"
			agstrSQL_GK = agstrSQL_GK & "         ,企業名称R"
			agstrSQL_GK = agstrSQL_GK & "         ,大分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,大分類名称"
			agstrSQL_GK = agstrSQL_GK & "         ,中分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,中分類名称"
			agstrSQL_GK = agstrSQL_GK & "         ,食材CD"
			agstrSQL_GK = agstrSQL_GK & "         ,食材名称"
			agstrSQL_GK = agstrSQL_GK & "         ,処理区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰCD"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰ名称"
			agstrSQL_GK = agstrSQL_GK & "         ,廃棄区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由CD"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由名称"
			agstrSQL_GK = agstrSQL_GK & "         ,単位"
			agstrSQL_GK = agstrSQL_GK & " ORDER BY 企業CD"
			agstrSQL_GK = agstrSQL_GK & "         ,大分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,中分類CD"
			agstrSQL_GK = agstrSQL_GK & "         ,食材CD"
			agstrSQL_GK = agstrSQL_GK & "         ,処理区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾒﾆｭｰCD"
			agstrSQL_GK = agstrSQL_GK & "         ,廃棄区分"
			agstrSQL_GK = agstrSQL_GK & "         ,ﾛｽ理由CD"
		End If
		
		afCrtSQL = agstrSQL_GK

	End If
	
End Function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	If CInt(apintError) <> SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
	End If
	
	'エラー分別
	Select Case apintError
	case 1
		'検索データはありませんでした。
		apstrMsg = MSG_INF007
	case 2
		apstrMsg = "在庫関連にデータの不備がありました。"
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		apstrMsg = MSG_INF007
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		apstrMsg = MSG_ERR001
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		apstrMsg = MSG_ERR002
	Case Else
		apstrMsg = "WKテーブルの作成に失敗しました。"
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