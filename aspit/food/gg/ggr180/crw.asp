<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*				: 2010/04/26 Rev 10.4.26 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : Rev 13.5.7 メニュー売上数計算のバグ修正 by 鈴木
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
    parent.fraCommand.imgPreview.removeAttribute("disabled");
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
			if agstrMZaikoFlg = 0 then
				if agstrShime >= agstrNengetu then
					agintFlg = 0					'在庫履歴指定
				Else
					agintFlg = 1					'在庫指定
				end if
				if format(dateadd("m",1,agstrShime),"yyyy/mm") = agstrNengetu then
					agintNengetuFlg = 1				'当月(在庫F指定)
				else
					agintNengetuFlg = 2				'翌月(在庫F指定)
				end if
			else
				agintNengetuFlg = 3					'入力月の当月＆入力月-1の翌月(在庫F指定)
			end if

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
					'objConn.RollbackTrans
					objConn.CommitTrans
					Call csOutputLogTxt(err.number, "asMain(crw.asp):ﾜｰｸ作成ｴﾗｰ", "Error", SESSION("PROCID"))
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
		objConn.CommitTrans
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

function afGetParams()
'************************************************************************
'*  関数名　　: function afGetParams() 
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
    if aglngDaiBunruiCd = "" then
        aglngDaiBunruiCd = "NOSELECT"
    end if    
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    if aglngTyuuBunruiCd = "" then
        aglngTyuuBunruiCd = "NOSELECT"
    end if
	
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
	
end function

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
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
	End Select
	
	afGetKigyo = True
End Function

function afGetMatubi()
'************************************************************************
'*  関数名　　: function afGetMatubi() 
'*  版数　　　: 001
'*  機能概要　: 対象年月度の月末日取得
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim Temp
	
	afGetMatubi = false
	
	call csGetGetudoDate(agstrNengetu,agstrShimebi,agintGetudoFlg,agstrSyonichi,agstrGetumatu)
	
	if agstrGetumatu = "" then 
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	agstrHeader = left(agstrNengetu,4) & "年" & right(agstrNengetu,2) & "月度"
	agstrHeader = agstrHeader & " (" & format(agstrSyonichi,"yyyy年mm月dd日") & " ～ " & format(agstrGetumatu,"yyyy年mm月dd日") & ")"
	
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
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	afGetTanka = false
	
	agstrSQL = "select 単価計算区分 from M_在庫ｺﾝﾄﾛｰﾙ where 企業CD = " & aglngKigyoCd
	select case cfGetSearchData(agstrSQL,agintKeisanKbn,False)
	case SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	end select
	
	afGetTanka = true
end function

function afInsSyokuzai(apintFlg)
'************************************************************************
'*  関数名　　: function afInsSyokuzai() 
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
	    
    agstrsql = "insert into SVG_食材ﾛｽ分析表 (企業CD,SESSIONID,作成日時,企業CDL,年月,店舗CD,店舗名称,部門CD,部門名称,"
	agstrSQL = agstrSQL & "大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称,処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,"
	agstrSQL = agstrSQL & "廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位,売上出庫数,廃棄出庫数,入力出庫数,売上数量,実棚出庫数,出庫差異数) "
		
    if apintFlg = 0 then
		if agintKeisanKbn = "0" then
			apstrFieldNM = "当月末最終仕入出庫単価"
		else
			apstrFieldNM = "当月末月別総平均単価"
		end if
		agstrSQl = agstrSQL & " select TableAAA.企業CD,'" & agstrSessionID & "','" & agstrSysDate & "'"
		agstrSQL = agstrSQL & ",'0','" & agstrHeader & "'"
		agstrSQL = agstrSQL & ",TableAAA.店舗CD,TableAAA.店舗名称,TableAAA.部門CD,TableAAA.部門名称"
		agstrSQL = agstrSQL & ",TableAAA.大分類CD,TableAAA.大分類名称,TableAAA.中分類CD,TableAAA.中分類名称"
		agstrSQL = agstrSQL & ",TableAAA.企業食材CD,TableAAA.企業食材名称,0,'0','',0,0,''"
		agstrSQL = agstrSQL & ",M_単位.単位名称,TableAAA.売上出庫数,TableAAA.廃棄出庫数,TableAAA.入力出庫数,0"

		'実棚出庫数,出庫差異数
		agstrSQL = agstrSQL & ",TableAAA.実棚出庫数,TableAAA.出庫差異数"

		agstrSQL = agstrSQL & " from M_単位 right join "
		agstrSQL = agstrSQL & " (select G_在庫履歴F.企業CD,VM_企業店舗食材.企業名称"
		agstrSQL = agstrSQL & ",G_在庫履歴F.店舗CD,VM_企業店舗食材.店舗名称"
		if agintKensakuJyouken = 1 then
			agstrSQL = agstrSQL & ",CASE WHEN G_在庫履歴F.部門CD = 0 THEN 0 ELSE G_在庫履歴F.部門CD END AS 部門CD"
			agstrSQL = agstrSQL & ",CASE WHEN G_在庫履歴F.部門CD = 0 THEN '未設定' ELSE M_部門.部門名称 END AS 部門名称"
		else
			agstrSQL = agstrSQL & ",0 as 部門CD,'aaa' as 部門名称"
		end if
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.大分類CD END AS 大分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称 IS NULL THEN '未設定' ELSE M_大分類.大分類名称 END AS 大分類名称"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
		agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称 IS NULL THEN '未設定' ELSE M_中分類.中分類名称 END AS 中分類名称"
		agstrSQL = agstrSQL & ",G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) as 売上出庫数,SUM(G_在庫履歴F.当月売上出庫数 * G_在庫履歴F." & apstrFieldNM & ") as 売上出庫金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月入力出庫数) as 入力出庫数,SUM(G_在庫履歴F.当月入力出庫数 * G_在庫履歴F." & apstrFieldNM & ") as 出庫入力金額"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) as 廃棄出庫数,SUM((G_在庫履歴F.当月食材廃棄数 + G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) * G_在庫履歴F." & apstrFieldNM & ") as 廃棄入力金額"
		agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
	
		'実棚出庫数,出庫差異数
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月売上出庫数) + SUM(G_在庫履歴F.当月入力出庫数) + SUM(G_在庫履歴F.当月食材廃棄数) + SUM(G_在庫履歴F.当月ﾒﾆｭｰ廃棄数) + SUM(G_在庫履歴F.当月棚卸出庫数) as 実棚出庫数"
		agstrSQL = agstrSQL & ",SUM(G_在庫履歴F.当月棚卸出庫数) as 出庫差異数"

		agstrSQL = agstrSQL & " from G_在庫履歴F "
		if agintKensakuJyouken = 1 then
			agstrSQL = agstrSQL & " left join M_部門 on "
			agstrSQL = agstrSQL & " G_在庫履歴F.企業CD = M_部門.企業CD "
			agstrSQL = agstrSQL & " and G_在庫履歴F.店舗CD = M_部門.店舗CD "
			agstrSQL = agstrSQL & " and G_在庫履歴F.部門CD = M_部門.部門CD "
		end if
		agstrSQL = agstrSQL & " inner join VM_企業店舗食材 left join M_大分類 on "
		agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_大分類.企業CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		agstrSQL = agstrSQL & " left join M_中分類 on "
		agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_中分類.企業CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
		agstrSQL = agstrSQL & " and VM_企業店舗食材.中分類CD = M_中分類.中分類CD on "
		agstrSQL = agstrSQL & " G_在庫履歴F.企業CD = VM_企業店舗食材.企業CD "
		agstrSQL = agstrSQL & " and G_在庫履歴F.店舗CD = VM_企業店舗食材.店舗CD "
		agstrSQL = agstrSQL & " and G_在庫履歴F.企業食材CD = VM_企業店舗食材.企業食材CD "
		agstrSQL = agstrSQL & " WHERE 1 = 1 "
			
		Select Case agstrProcID
		Case "0"		'通常機能
			agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & agintLogonKigyoCd
			agstrSQL = agstrSQL & " AND G_在庫履歴F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1","2"	'ｼﾞｰ/ｻﾞｰ機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND right('0000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
			agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫履歴F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"		'SVR機能
			If aglngKigyoCd <> "0" Then
				agstrSQL = agstrSQL & " AND G_在庫履歴F.企業CD = " & aglngKigyoCd
			End If
			agstrSQL = agstrSQL & " AND right('0000000'+convert(varchar,G_在庫履歴F.企業CD),8)"			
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
        '半製品は表示対象外とする
        agstrSQL = agstrSQL & " AND VM_企業店舗食材.半製品区分 = 0"
        'グループ集計--------------------------------
        agstrSQl = agstrSQL & " group by G_在庫履歴F.企業CD,VM_企業店舗食材.企業名称,G_在庫履歴F.店舗CD,VM_企業店舗食材.店舗名称"
        if agintKensakuJyouken = 1 then
			agstrSQl = agstrSQL & ",G_在庫履歴F.部門CD,M_部門.部門名称"
        end if
        agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称,VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
        agstrSQl = agstrSQL & ",G_在庫履歴F.企業食材CD,VM_企業店舗食材.企業食材名称,VM_企業店舗食材.新仕入先開始日"
        agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位,VM_企業店舗食材.単価単位"
        '-------------------------------------------
        agstrSQl = agstrSQL & ") as TableAAA on"
        agstrSQl = agstrSQL & " TableAAA.単価単位 = M_単位.単位CD "
		agstrSQl = agstrSQL & " Where TableAAA.実棚出庫数<>0 and TableAAA.出庫差異数<>0 "

    else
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
					agstrSQl = agstrSQL & " select 企業CD,SESSIONID,作成日付"
					agstrSQL = agstrSQL & ",'0','" & agstrHeader & "'"
					agstrSQL = agstrSQL & ",店舗CD,店舗名称"
					if agintKensakuJyouken = 1 then
						agstrSQl = agstrSQL & ",部門CD,部門名称"
					else
						agstrSQL = agstrSQL & ",0 as 部門CD,'aaa' as 部門名称"
					end if
					agstrSQl = agstrSQL & ",大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD,企業食材名称,処理区分"
					agstrSQl = agstrSQL & ",ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
					agstrSQl = agstrSQL & ",廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位名称,Sum(売上出庫数) as 売上出庫数"
					agstrSQl = agstrSQL & ",SUM(廃棄出庫数) as 廃棄出庫数,Sum(入力出庫数) as 入力出庫数,Sum(売上数量) as 売上数量"

					'実棚出庫数,出庫差異数
					agstrSQl = agstrSQL & ",Sum(実棚出庫数) as 実棚出庫数"
					agstrSQl = agstrSQL & ",Sum(出庫差異数) as 出庫差異数"

					agstrSQl = agstrSQL & " from ("
				else
					apstrFieldNM = "翌月"
					apstrYM = format(dateadd("m",-1,agstrNengetu),"yyyy/mm")
					agstrSQl = agstrSQl & " union "
				end if
			end select
			agstrSQl = agstrSQL & " select TableAAA.企業CD,'" & agstrSessionID & "' as SESSIONID,'" & agstrSysDate & "' as 作成日付"
			agstrSQL = agstrSQL & ",'0','" & agstrHeader & "'"
			agstrSQL = agstrSQL & ",TableAAA.店舗CD,TableAAA.店舗名称,TableAAA.部門CD,TableAAA.部門名称"
			agstrSQL = agstrSQL & ",TableAAA.大分類CD,TableAAA.大分類名称,TableAAA.中分類CD,TableAAA.中分類名称"
			agstrSQL = agstrSQL & ",TableAAA.企業食材CD,TableAAA.企業食材名称,0 as 処理区分,'0' as ﾒﾆｭｰCD,'' as ﾒﾆｭｰ名称,0 as 廃棄区分,0 as ﾛｽ理由CD,'' as ﾛｽ理由名称"
			agstrSQL = agstrSQL & ",M_単位.単位名称,TableAAA.売上出庫数 as 売上出庫数"
			agstrSQL = agstrSQL & ",TableAAA.廃棄出庫数 as 廃棄出庫数,TableAAA.入力出庫数 as 入力出庫数,0 as 売上数量"
			
			'実棚出庫数,出庫差異数
			agstrSQL = agstrSQL & ",TableAAA.実棚出庫数 as 実棚出庫数,TableAAA.出庫差異数 as 出庫差異数"

			agstrSQL = agstrSQL & " from M_単位 right join "
			agstrSQL = agstrSQL & " (select G_在庫F.企業CD,VM_企業店舗食材.企業名称"
			agstrSQL = agstrSQL & ",G_在庫F.店舗CD,VM_企業店舗食材.店舗名称"
			if agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & ",CASE WHEN G_在庫F.部門CD = 0 THEN 0 ELSE G_在庫F.部門CD END AS 部門CD"
				agstrSQL = agstrSQL & ",CASE WHEN G_在庫F.部門CD = 0 THEN '未設定' ELSE M_部門.部門名称 END AS 部門名称"
			else
				agstrSQL = agstrSQL & ",0 as 部門CD,'aaa' as 部門名称"
			end if
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.大分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.大分類CD END AS 大分類CD" 
			agstrSQL = agstrSQL & ",CASE WHEN M_大分類.大分類名称 IS NULL THEN '未設定' ELSE M_大分類.大分類名称 END AS 大分類名称"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.中分類CD IS NULL THEN 0 ELSE VM_企業店舗食材.中分類CD END AS 中分類CD"
			agstrSQL = agstrSQL & ",CASE WHEN M_中分類.中分類名称 IS NULL THEN '未設定' ELSE M_中分類.中分類名称 END AS 中分類名称"
			agstrSQL = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) as 売上出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "入力出庫数) as 入力出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "食材廃棄数 + G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) as 廃棄出庫数"
			agstrSQL = agstrSQL & ",CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrGetumatu & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END AS 単価単位"
			
			'実棚出庫数,出庫差異数
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "売上出庫数) + SUM(G_在庫F." & apstrFieldNM & "入力出庫数)"
			agstrSQL = agstrSQL & " + SUM(G_在庫F." & apstrFieldNM & "食材廃棄数) + SUM(G_在庫F." & apstrFieldNM & "ﾒﾆｭｰ廃棄数) + SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) as 実棚出庫数"
			agstrSQL = agstrSQL & ",SUM(G_在庫F." & apstrFieldNM & "棚卸出庫数) as 出庫差異数"
			
			agstrSQL = agstrSQL & " from G_在庫F "
			if agintKensakuJyouken = 1 then
				agstrSQL = agstrSQL & " left join M_部門 on "
				agstrSQL = agstrSQL & " G_在庫F.企業CD = M_部門.企業CD "
				agstrSQL = agstrSQL & " and G_在庫F.店舗CD = M_部門.店舗CD "
				agstrSQL = agstrSQL & " and G_在庫F.部門CD = M_部門.部門CD "
			end if
			agstrSQL = agstrSQL & " inner join VM_企業店舗食材 left join M_大分類 on "
			agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_大分類.企業CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			agstrSQL = agstrSQL & " left join M_中分類 on "
			agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_中分類.企業CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = M_中分類.大分類CD "
			agstrSQL = agstrSQL & " and VM_企業店舗食材.中分類CD = M_中分類.中分類CD on "
			agstrSQL = agstrSQL & " G_在庫F.企業CD = VM_企業店舗食材.企業CD "
			agstrSQL = agstrSQL & " and G_在庫F.店舗CD = VM_企業店舗食材.店舗CD "
			agstrSQL = agstrSQL & " and G_在庫F.企業食材CD = VM_企業店舗食材.企業食材CD "
			agstrSQL = agstrSQL & " WHERE 1 = 1 "
			
			Select Case agstrProcID
			Case "0"	'通常機能
				agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & agintLogonKigyoCd
				agstrSQL = agstrSQL & " AND G_在庫F.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
			Case "1"	'ｼﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND right('0000000'+convert(varchar,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "2"	'ｻﾞｰ機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND right('0000000'+convert(varchar,G_在庫F.企業CD),8)"			
				agstrSQL = agstrSQL & " +right('000'+convert(varchar,G_在庫F.店舗CD),4) IN (" & agstrKigyoTenpoCSV & ")"
			Case "3"	'SVR機能
				If aglngKigyoCd <> "0" Then
					agstrSQL = agstrSQL & " AND G_在庫F.企業CD = " & aglngKigyoCd
				End If
				agstrSQL = agstrSQL & " AND right('0000000'+convert(varchar,G_在庫F.企業CD),8)"			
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
			'半製品は表示対象外とする
			agstrSQL = agstrSQL & " AND VM_企業店舗食材.半製品区分 = 0"
			'グループ集計--------------------------------
			agstrSQl = agstrSQL & " group by G_在庫F.企業CD,VM_企業店舗食材.企業名称,G_在庫F.店舗CD,VM_企業店舗食材.店舗名称"
			if agintKensakuJyouken = 1 then
				agstrSQl = agstrSQL & ",G_在庫F.部門CD,M_部門.部門名称"
			end if
			agstrSQl = agstrSQL & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称,VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
			agstrSQl = agstrSQL & ",G_在庫F.企業食材CD,VM_企業店舗食材.企業食材名称,VM_企業店舗食材.新仕入先開始日"
			agstrSQl = agstrSQL & ",VM_企業店舗食材.新単価単位,VM_企業店舗食材.単価単位"
			'-------------------------------------------
			agstrSQl = agstrSQL & ") as TableAAA on"
			agstrSQl = agstrSQL & " TableAAA.単価単位 = M_単位.単位CD "
			agstrSQl = agstrSQL & " Where TableAAA.実棚出庫数<>0 and TableAAA.出庫差異数<>0 "
			if agintNengetuFlg <> 3 then 
				exit for
			else
				if aplngIdx = 1 then
					agstrSQl = agstrSQL & " ) as Tablebbb "
					'在庫ｺﾝﾄﾛｰﾙﾏｽﾀなしの場合のグループ集計--------------------------------
					agstrSQl = agstrSQL & " group by 企業CD,店舗CD,店舗名称,SESSIONID,作成日付"
					if agintKensakuJyouken = 1 then
						agstrSQl = agstrSQL & ",部門CD,部門名称"
					end if
					agstrSQl = agstrSQL & ",大分類CD,大分類名称,中分類CD,中分類名称"
					agstrSQl = agstrSQL & ",廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称"
					agstrSQl = agstrSQL & ",企業食材CD,企業食材名称,単位名称,処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
					'-------------------------------------------
				end if
			end if
	    next
    end if
    
	select case cfExecSql(agstrSql)
	case false
		exit function
	end select

	afInsSyokuzai = true
	
end function

function afInsMenu()
'************************************************************************
'*  関数名　　: function afInsMenu() 
'*  版数　　　: 001
'*  機能概要　: メニューデータ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	afInsMenu = false
	
    agstrsql = "insert into SVG_食材ﾛｽ分析表 (企業CD,SESSIONID,作成日時,企業CDL,年月,店舗CD,店舗名称,部門CD,部門名称,"
	agstrSQL = agstrSQL & "大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称,処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,"
	agstrSQL = agstrSQL & "廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位,売上出庫数,廃棄出庫数,入力出庫数,売上数量) "

	agstrSQL = agstrSQL & " select G_出庫F.企業CD,'" & agstrSessionID & "','" & agstrSysDate & "'"
	agstrSQL = agstrSQL & ",'0','" & agstrHeader & "'"
	agstrSQL = agstrSQL & ",G_出庫F.店舗CD,SVG_食材ﾛｽ分析表.店舗名称"
	if agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD,SVG_食材ﾛｽ分析表.部門名称"
	else
		agstrSQL = agstrSQL & ",0,'aaa'"
	end if
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD,SVG_食材ﾛｽ分析表.大分類名称,SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称,SVG_食材ﾛｽ分析表.食材CD,SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",1,case when G_出庫F.ﾒﾆｭｰCD is null then '0' else G_出庫F.ﾒﾆｭｰCD end as ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,0,0,'','',Sum(G_出庫F.出庫数量),0,0,0"
	agstrSQL = agstrSQL & " from G_出庫F left join SVG_食材ﾛｽ分析表 on "
	agstrSQL = agstrSQL & " G_出庫F.企業CD = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & " and G_出庫F.店舗CD = SVG_食材ﾛｽ分析表.店舗CD "
	if agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & " and G_出庫F.部門CD = SVG_食材ﾛｽ分析表.部門CD "
	END IF
	agstrSQL = agstrSQL & " and G_出庫F.企業食材CD = SVG_食材ﾛｽ分析表.食材CD "
	agstrSQL = agstrSQL & " left join M_店舗ﾒﾆｭｰ on "
	agstrSQL = agstrSQL & " G_出庫F.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
	agstrSQL = agstrSQL & " and G_出庫F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
	agstrSQL = agstrSQL & " and G_出庫F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	agstrSQL = agstrSQL & " where G_出庫F.企業CD = " & aglngKigyoCd
	agstrSQL = agstrSQL & " and G_出庫F.出庫区分 = 0 "
	agstrSQL = agstrSQL & " and G_出庫F.出庫日 >= '" & agstrSyonichi & "'"
	agstrSQL = agstrSQL & " and G_出庫F.出庫日 <= '" & agstrGetumatu & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.作成日時 = '" & agstrSysDate & "'"
	
	agstrSQL = agstrSQL & " group by G_出庫F.企業CD "
	agstrSQL = agstrSQL & ",G_出庫F.店舗CD,SVG_食材ﾛｽ分析表.店舗名称"
	if agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD,SVG_食材ﾛｽ分析表.部門名称"
	end if
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD,SVG_食材ﾛｽ分析表.大分類名称,SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称,SVG_食材ﾛｽ分析表.食材CD,SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",G_出庫F.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	
	select case cfExecSql(agstrSql)
	case false
		exit function
	end select
	
	afInsMenu = true
end function

function afUpdMenu()
'************************************************************************
'*  関数名　　: function afUpdMenu() 
'*  機能概要　: メニューデータ更新
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 13.5.7 メニュー売上数計算のバグ修正 by 鈴木
'************************************************************************
	afUpdMenu = false

	agstrSQL = "update SVG_食材ﾛｽ分析表 set 売上数量 = AAA.数量の合計 "
	agstrSQL = agstrSQL & " from SVG_食材ﾛｽ分析表"
	agstrSQL = agstrSQL & " inner join ("
	agstrSQL = agstrSQL & " select"
	agstrSQL = agstrSQL & " 企業CD"
	agstrSQL = agstrSQL & ",店舗CD"
	agstrSQL = agstrSQL & ",ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & ",Sum(数量) as 数量の合計"
	agstrSQL = agstrSQL & " from A_月別ﾒﾆｭｰF"
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD
	agstrSQL = agstrSQL & " and 売上年月 = '" & agstrNengetu & "'"
	agstrSQL = agstrSQL & " group by"
	agstrSQL = agstrSQL & " 企業CD"
	agstrSQL = agstrSQL & ",店舗CD"
	agstrSQL = agstrSQL & ",ﾒﾆｭｰCD) as AAA "
	agstrSQL = agstrSQL & "  on AAA.企業CD = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & " and AAA.店舗CD = SVG_食材ﾛｽ分析表.店舗CD "
	agstrSQL = agstrSQL & " and AAA.ﾒﾆｭｰCD = SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD"
	agstrSQL = agstrSQL & " where SVG_食材ﾛｽ分析表.企業CD = " & aglngKigyoCD
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD <> '0' "
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.処理区分 = 1 "
	
	select case cfExecSql(agstrSql)
	case FALSE
		exit function
	end select
	
	afUpdMenu = true
end function

function afInsLoss()
'************************************************************************
'*  関数名　　: function afInsLoss() 
'*  版数　　　: 001
'*  機能概要　: ロスデータ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	afInsLoss = false
	
	agstrsql = "insert into SVG_食材ﾛｽ分析表 (企業CD,SESSIONID,作成日時,企業CDL,年月,店舗CD,店舗名称,部門CD,部門名称,"
	agstrSQL = agstrSQL & "大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称,処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,"
	agstrSQL = agstrSQL & "廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位,売上出庫数,廃棄出庫数,入力出庫数,売上数量) "
	agstrSQL = agstrSQL & " select SVG_食材ﾛｽ分析表.企業CD,'" & agstrSessionID & "','" & agstrSysDate & "'"
	agstrSQL = agstrSQL & ",'0','" & agstrHeader & "'"
	agstrSQL = agstrSQL & ",G_食材廃棄F.店舗CD,SVG_食材ﾛｽ分析表.店舗名称"
	if agintKensakuJyouken = 1 then
		agstrSQl = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD,SVG_食材ﾛｽ分析表.部門名称"
	else
		agstrSQl = agstrSQL & ",0,'aaa'"
	END IF
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD,SVG_食材ﾛｽ分析表.大分類名称,SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称,G_食材廃棄F.企業食材CD,SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",2,0,M_廃棄理由.廃棄理由名称,G_食材廃棄F.廃棄区分"
	agstrSQL = agstrSQL & ",case when G_食材廃棄F.廃棄理由CD is null then 0 else G_食材廃棄F.廃棄理由CD end as 廃棄理由CD"
	agstrSQl = agstrSQL & ",M_廃棄理由.廃棄理由名称,'',0"
	agstrSQL = agstrSQL & ",sum(G_食材廃棄F.廃棄数量),0,0"
	agstrSQL = agstrSQL & " from (select * from G_食材廃棄F where 廃棄区分 = 1"
	agstrSQL = agstrSQL & " union select * from G_食材廃棄F where 廃棄区分 = 0 and ﾒﾆｭｰ区分 = 0"
	agstrSQL = agstrSQL & " union select ID,企業CD,店舗CD,部門CD,廃棄日,1 as 廃棄区分,ﾒﾆｭｰ区分,ﾒﾆｭｰCD,企業食材CD,廃棄理由CD,廃棄数量,"
	agstrSQL = agstrSQL & "              廃棄金額,廃棄単価,ﾕｰｻﾞID,更新日付 from G_食材廃棄F where 廃棄区分 = 0 and ﾒﾆｭｰ区分 = 1) as G_食材廃棄F "
	agstrSQL = agstrSQL & " inner join M_廃棄理由 on "
	agstrSQL = agstrSQL & " G_食材廃棄F.企業CD = M_廃棄理由.企業CD"
	agstrSQL = agstrSQL & " and G_食材廃棄F.廃棄区分 = M_廃棄理由.廃棄区分"
	agstrSQL = agstrSQL & " and G_食材廃棄F.廃棄理由CD = M_廃棄理由.廃棄理由CD"
	agstrSQL = agstrSQL & " left join SVG_食材ﾛｽ分析表 on "
	agstrSQL = agstrSQL & " G_食材廃棄F.企業CD = SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & " and G_食材廃棄F.店舗CD = SVG_食材ﾛｽ分析表.店舗CD "
	if agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & " and G_食材廃棄F.部門CD = SVG_食材ﾛｽ分析表.部門CD "
	END IF
	agstrSQL = agstrSQL & " and G_食材廃棄F.企業食材CD = SVG_食材ﾛｽ分析表.食材CD "
	agstrSQL = agstrSQL & " where G_食材廃棄F.廃棄日 >= '" & agstrSyonichi & "'"
	agstrSQL = agstrSQL & " and G_食材廃棄F.廃棄日 <= '" & agstrGetumatu & "'"
	
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.企業Cd = " & aglngKigyoCD
	
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.ﾒﾆｭｰCD = '0' "
	'agstrSQL = agstrSQL & " and SVG_食材ﾛｽ分析表.処理区分 = 1 "
	agstrSQL = agstrSQL & " group by SVG_食材ﾛｽ分析表.企業CD "
	agstrSQL = agstrSQL & ",G_食材廃棄F.店舗CD,SVG_食材ﾛｽ分析表.店舗名称"
	if agintKensakuJyouken = 1 then
		agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.部門CD,SVG_食材ﾛｽ分析表.部門名称"
	END IF
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.大分類CD,SVG_食材ﾛｽ分析表.大分類名称,SVG_食材ﾛｽ分析表.中分類CD"
	agstrSQL = agstrSQL & ",SVG_食材ﾛｽ分析表.中分類名称,G_食材廃棄F.企業食材CD,SVG_食材ﾛｽ分析表.食材名称"
	agstrSQL = agstrSQL & ",G_食材廃棄F.廃棄区分,G_食材廃棄F.廃棄理由CD,M_廃棄理由.廃棄理由名称"
	
	select case cfExecSql(agstrSql)
	case false
		exit function
	end select
	
	afInsLoss = true
	
end function

function afInsSougou()
'************************************************************************
'*  関数名　　: function afInsSougou() 
'*  版数　　　: 001
'*  機能概要　: 総合計データ作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/28 Ver 001 版数を001とする  by oisi
'************************************************************************
	afInsSougou = false
	
    '企業が1企業かつ、店舗別で店舗選択なし、または部門別で部門選択なしの場合は、総合計出力
	if UBound(agstrKigyoData) = 0 and ((agintKensakuJyouken = "0" and aglngTenpoCd = "NOSELECT") or (agintKensakuJyouken = "1" and aglngBumonCd = "NOSELECT")) then
	
		agstrsql = "insert into SVG_食材ﾛｽ分析表 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R,店舗CD,店舗名称,部門CD,部門名称,"
		agstrSQL = agstrSQL & "大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称,処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,"
		agstrSQL = agstrSQL & "廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位,売上出庫数,廃棄出庫数,入力出庫数,実棚出庫数,出庫差異数,売上数量,年月) "
		'SQL文作成
		agstrSQL = agstrSQL & afCrtSQL(1)
		
		select case cfExecSql(agstrSql)
		case false
			Call csOutputLogTxt(err.number, "afInsSougou(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", SESSION("PROCID"))
			exit function
		end select
		
	end if
	
	afInsSougou = true
	
end function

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

function afChkExist()
'************************************************************************
'*  関数名　　: function afChkExist() 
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
    
    select case cfMkArraySearchData(apstrSQL,apstrResutl,apTemp,True)
    case SQL_SUCCESS
        if apstrResutl = 0 then
		    call asErrorHTML(1)
            exit function
        end if
    case SQL_DATA_NONE
		call asErrorHTML(SQL_DATA_NONE)
        exit function
    case SQL_NG
		call asErrorHTML(SQL_NG)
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
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim apstrSQL                'SQL
	
	agstrSQL = "SELECT 明細.*"
	agstrSQL = agstrSQL & "," & agintKensakuJyouken & " as 検索条件"
	agstrSQL = agstrSQL & ",0 AS H処理区分"
	agstrSQL = agstrSQL & ",H単位"
	agstrSQL = agstrSQL & ",H売上出庫数"
	agstrSQL = agstrSQL & ",H廃棄出庫数"
	agstrSQL = agstrSQL & ",H入力出庫数"
	agstrSQL = agstrSQL & ",H実棚出庫数"
	agstrSQL = agstrSQL & ",H出庫差異数"
	agstrSQL = agstrSQL & " FROM SVG_食材ﾛｽ分析表 AS 明細"
	agstrSQL = agstrSQL & " LEFT JOIN ("
	agstrSQL = agstrSQL & " SELECT *"
	agstrSQL = agstrSQL & ",単位 AS H単位"
	agstrSQL = agstrSQL & ",売上出庫数 AS H売上出庫数"
	agstrSQL = agstrSQL & ",廃棄出庫数 AS H廃棄出庫数"
	agstrSQL = agstrSQL & ",入力出庫数 AS H入力出庫数"
	agstrSQL = agstrSQL & ",実棚出庫数 AS H実棚出庫数"
	agstrSQL = agstrSQL & ",出庫差異数 AS H出庫差異数"
    agstrSQL = agstrSQL & " FROM SVG_食材ﾛｽ分析表"
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'" 
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " AND 処理区分 = 0"
	'agstrSQL = agstrSQL & " AND 企業CD <> 99999999" ←総合計ページが出力されなくなるのでコメントアウト
	agstrSQL = agstrSQL & " ) AS ヘッダ"
    agstrSQL = agstrSQL & "    ON 明細.SESSIONID = ヘッダ.SESSIONID"
    agstrSQL = agstrSQL & "   AND 明細.作成日時 = ヘッダ.作成日時"
    agstrSQL = agstrSQL & "   AND 明細.企業CD = ヘッダ.企業CD"
    agstrSQL = agstrSQL & "   AND 明細.店舗CD = ヘッダ.店舗CD"
    agstrSQL = agstrSQL & "   AND 明細.部門CD = ヘッダ.部門CD"
    agstrSQL = agstrSQL & "   AND 明細.大分類CD = ヘッダ.大分類CD"
    agstrSQL = agstrSQL & "   AND 明細.中分類CD = ヘッダ.中分類CD"
    agstrSQL = agstrSQL & "   AND 明細.食材CD = ヘッダ.食材CD"
	agstrSQL = agstrSQL & " WHERE 明細.SESSIONID = '" & agstrSessionID & "'" 
	agstrSQL = agstrSQL & " AND 明細.作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " ORDER BY 明細.企業CD,明細.店舗CD,明細.部門CD,明細.大分類CD,明細.中分類CD,明細.食材CD,明細.処理区分,明細.ﾒﾆｭｰCD,明細.廃棄区分,明細.ﾛｽ理由CD"
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ggr180.xml"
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
'		'ActiveX Controlのコードを作成します。
'		call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	else '<!-- rptServer.RunReport() 失敗 -->
		call SendRunReportError()
	end if
	
'	Set rptServer = Nothing
	
	call CloseAndCleanup()
	
end sub

function afCrtSQL(pGokeiFlg)
'************************************************************************
'*  関数名　　: function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
       
    if pGokeiFlg = 0 then   
		agstrSQL = "select * from SVG_食材ﾛｽ分析表"
		agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & agstrSysDate & "'"
	'	agstrSQL = agstrSQL & " and (売上出庫数<>0 or 廃棄出庫数<>0 or 入力出庫数<>0)"
		if agintKensakuJyouken = 0 then
			agstrSQL = agstrSQL & " order by 企業CD,店舗CD,大分類CD,中分類CD,食材CD,処理区分,ﾒﾆｭｰCD,廃棄区分,ﾛｽ理由CD"
		else
			agstrSQL = agstrSQL & " order by 企業CD,店舗CD,部門CD,大分類CD,中分類CD,食材CD,処理区分,ﾒﾆｭｰCD,廃棄区分,ﾛｽ理由CD"
		end if

	    afCrtSQL = agstrSQL

	else
		agstrSQL_GK = "select "
		agstrSQL_GK = agstrSQL_GK & " '" & agstrSessionID & "' as SESSIONID"
		agstrSQL_GK = agstrSQL_GK & ",'" & agstrSysDate & "' as 作成日時"
		agstrSQL_GK = agstrSQL_GK & ",'99999999' as 企業CD"
		agstrSQL_GK = agstrSQL_GK & ",企業CDL,企業名称L,企業名称R"
		If agintKensakuJyouken = "1" And aglngTenpoCd <> "NOSELECT"  And aglngBumonCd = "NOSELECT" Then
			agstrSQL_GK = agstrSQL_GK & ",店舗CD,店舗名称"
		Else
			agstrSQL_GK = agstrSQL_GK & ",'9999' as 店舗CD,'' as 店舗名称"
		End If
		agstrSQL_GK = agstrSQL_GK & ",'9999' as 部門CD,'' as 部門名称"
		agstrSQL_GK = agstrSQL_GK & ",大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称"
		agstrSQL_GK = agstrSQL_GK & ",処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位"
		agstrSQL_GK = agstrSQL_GK & ",SUM(売上出庫数) as 売上出庫数,SUM(廃棄出庫数) as 廃棄出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(入力出庫数) as 入力出庫数,SUM(実棚出庫数) as 実棚出庫数"
		agstrSQL_GK = agstrSQL_GK & ",SUM(出庫差異数) as 出庫差異数,SUM(売上数量) as 売上数量"
		agstrSQL_GK = agstrSQL_GK & ",'" & agstrHeader & "' as 年月"
		agstrSQL_GK = agstrSQL_GK & " from SVG_食材ﾛｽ分析表"
		agstrSQL_GK = agstrSQL_GK & " where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & agstrSysDate & "'"
		if agintKensakuJyouken <> 0 and aglngTenpoCd <> "NOSELECT" then
			agstrSQL_GK = agstrSQL_GK & " group by 企業CDL,企業名称L,企業名称R,店舗CD,店舗名称,大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称"
			agstrSQL_GK = agstrSQL_GK & ",処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位"
			agstrSQL_GK = agstrSQL_GK & " order by 企業CD,店舗CD,大分類CD,中分類CD,食材CD,処理区分,ﾒﾆｭｰCD,廃棄区分,ﾛｽ理由CD"
		else
			agstrSQL_GK = agstrSQL_GK & " group by 企業CDL,企業名称L,企業名称R,大分類CD,大分類名称,中分類CD,中分類名称,食材CD,食材名称"
			agstrSQL_GK = agstrSQL_GK & ",処理区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,廃棄区分,ﾛｽ理由CD,ﾛｽ理由名称,単位"
			agstrSQL_GK = agstrSQL_GK & " order by 企業CD,大分類CD,中分類CD,食材CD,処理区分,ﾒﾆｭｰCD,廃棄区分,ﾛｽ理由CD"
		end if
		
		afCrtSQL = agstrSQL_GK

	end if
	
end function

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
	select case apintError
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "在庫関連にデータの不備がありました"
	Case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	Case SQL_NG
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	Case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	Case Else
		apstrMsg = "WKテーブルの作成に失敗しました"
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