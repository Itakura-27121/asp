<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : 
'*  更新履歴    : Rev 13.7.29 アイビー向け開発のためggf140より分割し作成 by 江崎
'*  更新履歴    : Rev 14.5.19 洗い替え単価を使用しないように変更 by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agstrTaisyoYM				'対象年月
	Dim aglngKigyoCd				'企業CD
	Dim agstrKensakuJoken			'検索条件
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim agstrTenpoNm				'店舗名称
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim agstrBumonNm				'部門名称
	Dim aglngDaiBunruiCd			'大分類ｺｰﾄﾞ
	Dim aglngTyuuBunruiCd			'中分類ｺｰﾄﾞ
	Dim agstrSyokuzaiCd				'食材ｺｰﾄﾞ
	Dim agstrSyokuzaiNm				'食材名称

	Dim agstrShimeYM_Last			'締年月	
	Dim agstrGetudo					'ｼｽﾃﾑ月度
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim agintEditFlg				'表示方法
	Dim agintError					'ｴﾗｰ用変数

	Dim agZenzan_Su					'前月残数量
	Dim agZenzan_Tan				'前月残単価
	Dim agZenzan_Kin				'前月残金額
	Dim agTouzan_Kin				'当月残金額
	Dim agTouzan_Su					'当月残数量

	'レポート用変数
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
    Dim agstrHeader					'対象期間

    Dim agstrDateF					'対象日From
	Dim agstrDateT					'対象日To
	Dim agstrTankaNm					
	Dim agintShimeFlg 

	Dim agintTenpoKbn				'店舗区分
	Dim agintTaisyoTenpoKbn			'対象店舗区分
	Dim agstrMZaikoFlg				'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ有り無し
	Dim agstrSQL
    Dim agstrSessionID				'セッションID   
	Dim agstrSysDate				'システム日付
    Dim agstrProcID
    Dim agintLogonKigyoCd			'ﾛｸﾞｲﾝ企業CD
	Dim agstrUserID					'ﾕｰｻﾞｰID
	
	Dim agintKeihiZaikoKeijoKbn     '経費科目在庫計上区分（0：計上しない、1：計上する）
	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

//-->
</script>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'パラメータ情報の取得
	call asGetParams
	
	Call csSetPGSTATUS_Bar(3)
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(True, agstrSysDate)
	End If
	
	'店舗マスタの情報取得
	if aglngTenpoCd = "NOSELECT" then
		agstrTenpoNm = "選択なし"
	else
		if afGetTenpo() = false then exit sub
	end if
	
	Call csSetPGSTATUS_Bar(3)
	
	'部門マスタの情報取得
	select case aglngBumonCd
	case ""
		agstrBumonNm = "&nbsp"
	case "0"
		agstrBumonNm = "未設定"
	case "NOSELECT"
		agstrBumonNm = "選択なし"
	case else
		if afGetBumon() = false then exit sub
	end select

	Call csSetPGSTATUS_Bar(3)
	
	'企業食材マスタの情報取得
	if agstrSyokuzaiCd = "NOSELECT" then
		agstrSyokuzaiNm = "選択なし"
	else
	    if afGetSyokuzai() = false then exit sub
	end if	

	Call csSetPGSTATUS_Bar(2)
	
	'締情報、単価計算区分の取得
	if afGetControlM() = false then exit sub

	'対象期間編集
	if afGetHiduke() = false then exit sub

	Call csSetPGSTATUS_Bar(3)
	
	'プレビュー表示
	if afOpenRpt() =false then exit sub		
	
End sub
%>

<%
Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	'セッションID
	agstrSessionID = session.SessionID
	'システム日付
	agstrSysDate = cfSetDatetime()
	'プロセスID
	agstrProcID = Right(Session("PROCID"),1)
	'ﾛｸﾞｲﾝﾕｰｻﾞID
	agstrUserID = Session("LogonID")
	'ログイン企業コード
    agintLogonKigyoCd = Session("wk_ComCD")
	
	'企業コード
	aglngKigyoCd = Request("hidKigyoCd")
    
	'対象年月度
	agstrTaisyoYM = Request("hidTaisyoYM")
	'ｼｽﾃﾑ月度
	agstrGetudo = Request("hidYM_Getsudo")

	'検索条件
	agstrKensakuJoken = Request("hidKensakuJoken")

	'店舗コード
	aglngTenpoCd = Request("hidTenpoCd")
	
	'店舗名称
	agstrTenpoNm = Request("hidTenpoNm")

	'部門コード
	if agstrKensakuJoken = "1" then
		aglngBumonCd = Request("hidBumonCd")
	else	'店舗別の場合は表示なし
		aglngBumonCd = 0
	end if

	'部門名称
	agstrBumonNm = Request("hidBumonNm")

	'食材大分類コード
	aglngDaiBunruiCd = Request("hidDaiBunruiCd")

	'食材中分類コード
	aglngTyuuBunruiCd = Request("hidTyuuBunruiCd")

	'食材コード
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")

	'食材名称
	agstrSyokuzaiNm = Request("hidSyokuzaiNm")

	'店舗区分
	agintTenpoKbn =  Request("hidTenpoKbn")
End sub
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
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xobjSvf		'帳票エンジン
Dim apstrSql				'検索SQL文
Dim aplngMeisaiCnt			'ﾃﾞｰﾀ保存件数
Dim apstrMeisaiTbl()		'ﾃﾞｰﾀ格納文字列

	afOpenRpt = false
	
	Call csSetPGSTATUS_Bar(1)
	
	'前月残取得
	If Not afGetZengetsuZan Then Exit Function
    
	Call csSetPGSTATUS_Bar(1)
	
	'棚卸出庫取得
	If Not afGetTanasyukko Then Exit Function

	Call csSetPGSTATUS_Bar(1)
	
	'SQL文作成
	If Not asMakeSql_rpt Then Exit Function
	
	Call csSetPGSTATUS_Bar(1)
	
	If Not afUpdateWorkDataDisplayName Then Exit Function
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む

On Error Resume Next
	
	apstrSql = "SELECT *"
	apstrSql = apstrSql & "," & agstrKensakuJoken & " AS 検索条件"
	apstrSql = apstrSql & "  FROM SVG_食材入出庫明細出力"
	apstrSql = apstrSql & " WHERE SESSIONID = " & agstrSessionID
	apstrSql = apstrSql & "   AND 作成日時 = '" & agstrSysDate & "'"
	apstrSql = apstrSql & " ORDER BY 入出庫日,区分"
	
	select case cfMkArraySearchData(apstrSql,aplngMeisaiCnt,apstrMeisaiTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	end select
	
'SVF作成
'★★★★ここから★★★★★
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tgf140_2.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSysDate)
	End If
	
	if bRunSuccess then ' 成功
		Call SendActiveXHTML_PDF(True, "opener.parent.fraTitle.asWindowReload();")
	else '<!-- rptServer.RunReport() 失敗 -->
		call SendRunReportError()
	end if
			
	call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>

<%
Function asMakeSql_rpt()
'************************************************************************
'*  関数名		: Function asMakeSql_rpt() 
'*  版数		: 001
'*  機能概要	: 食材入出庫一覧用検索SQL文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/01/18 Ver 001 版数を001とする  by 中本
'*				: 2010/05/11 Ver 002 SVF機能対応 by oisi
'************************************************************************
	Dim apstrTblNm
	Dim apstrSql
	Dim apstrWhere		'Where句
	const apRIREKI = 1	
	Dim apstrUnionSql	'SQL
	Dim apstrInsSql
	
	asMakeSql_rpt = False
	
On Error Resume Next

	agintShimeFlg = 0

	'締処理済みか？
	if agstrShimeYM_Last>=agstrTaisyoYM then
		agintShimeFlg = apRIREKI
		'単価計算区分
		if agintTankaKbn = "0" then	
			agstrTankaNm = "当月末最終仕入出庫単価"
		else
			agstrTankaNm = "当月末月別総平均単価"
		end if
	end if
	
	
	'SELECT句--------------------------------------------------------------------------------------------

	'仕入入庫（区分1）
	call asMakeSql_Shiire(apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'本部振替入庫（区分2）
	call asMakeSql_NyuSyukko(2,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "
	
	'移動入庫（区分3）
	call asMakeSql_NyuSyukko(3,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'売上出庫（区分4）
	call asMakeSql_NyuSyukko(4,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'入力出庫（区分5）
	call asMakeSql_NyuSyukko(5,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'本部振替出庫（区分6）
	call asMakeSql_NyuSyukko(6,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'移動出庫（区分7）
	call asMakeSql_NyuSyukko(7,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "
	
	'ﾒﾆｭｰ廃棄出庫（区分8）
	call asMakeSql_NyuSyukko(8,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "
	
	'食材廃棄出庫（区分9）
	call asMakeSql_NyuSyukko(9,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'棚卸出庫（区分99）
	call asMakeSql_NyuSyukko(99,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'生産入庫（区分0）
	call asMakeSql_NyuSyukko(0,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql & " UNION ALL "

	'生産出庫（区分10）
	call asMakeSql_NyuSyukko(10,apstrUnionSql)
	apstrSQL = apstrSQL & apstrUnionSql

	
	'INSERT句
	apstrInsSql = ""
	apstrInsSql = apstrInsSql & "INSERT INTO SVG_食材入出庫明細出力"
	apstrInsSql = apstrInsSql & "     ( SESSIONID"
	apstrInsSql = apstrInsSql & "     , 作成日時"
	apstrInsSql = apstrInsSql & "     , 企業CD"
	apstrInsSql = apstrInsSql & "     , 企業CDL"
	apstrInsSql = apstrInsSql & "     , 企業名称L"
	apstrInsSql = apstrInsSql & "     , 店舗CD"
	apstrInsSql = apstrInsSql & "     , 店舗名称"
	apstrInsSql = apstrInsSql & "     , 企業名称R"
	apstrInsSql = apstrInsSql & "     , 部門CD"
	apstrInsSql = apstrInsSql & "     , 部門名称"
	apstrInsSql = apstrInsSql & "     , 企業食材CD"
	apstrInsSql = apstrInsSql & "     , 企業食材名称"
	apstrInsSql = apstrInsSql & "     , 入出庫日"
	apstrInsSql = apstrInsSql & "     , 区分"
	apstrInsSql = apstrInsSql & "     , 区分名称"
	apstrInsSql = apstrInsSql & "     , 数量"
	apstrInsSql = apstrInsSql & "     , 金額"
	apstrInsSql = apstrInsSql & "     , 前月残数量"
	apstrInsSql = apstrInsSql & "     , 前月残金額"
	apstrInsSql = apstrInsSql & "     , 当月残数量"
	apstrInsSql = apstrInsSql & "     , 当月残金額"
	apstrInsSql = apstrInsSql & "     , 年月"
	apstrInsSql = apstrInsSql & "     ) "
	apstrInsSql = apstrInsSql & "SELECT " & agstrSessionID & " AS SESSIONID"
	apstrInsSql = apstrInsSql & "     , '" & agstrSysDate & "' AS 作成日時"
	apstrInsSql = apstrInsSql & "     , " & aglngKigyoCd & " AS 企業CD"
	apstrInsSql = apstrInsSql & "     , 0 AS 企業CDL"
	apstrInsSql = apstrInsSql & "     , '' AS 企業名称L"
	apstrInsSql = apstrInsSql & "     , " & aglngTenpoCd & " AS 店舗CD"
	apstrInsSql = apstrInsSql & "     , '" & agstrTenpoNm & "' AS 店舗名称"
	apstrInsSql = apstrInsSql & "     , '' AS 企業名称R"
	If aglngBumonCd = "NOSELECT" Then
		apstrInsSql = apstrInsSql & " , 0 AS 部門CD"
	Else
		apstrInsSql = apstrInsSql & " , '" & aglngBumonCd & "' AS 部門CD"
	End If
	apstrInsSql = apstrInsSql & "     , '" & agstrBumonNm & "' AS 部門名称"
	apstrInsSql = apstrInsSql & "     , '" & agstrSyokuzaiCd & "' AS 企業食材CD"
	apstrInsSql = apstrInsSql & "     , '" & agstrSyokuzaiNm & "' AS 企業食材名称"
	apstrInsSql = apstrInsSql & "     , 入出庫日"
	apstrInsSql = apstrInsSql & "     , 区分"
	apstrInsSql = apstrInsSql & "     , 区分名称"
	apstrInsSql = apstrInsSql & "     , SUM(数量) AS 数量"
	apstrInsSql = apstrInsSql & "     , SUM(金額) AS 金額"
	apstrInsSql = apstrInsSql & "     , " & agZenzan_Su & " AS 前月残数量"
	apstrInsSql = apstrInsSql & "     , " & agZenzan_Kin & " AS 前月残金額"
	apstrInsSql = apstrInsSql & "     , " & agTouzan_Su & " AS 当月残数量"
	apstrInsSql = apstrInsSql & "     , " & agTouzan_Kin & " AS 当月残金額"
	apstrInsSql = apstrInsSql & "     , '" & agstrHeader & "' AS 年月"
	apstrInsSql = apstrInsSql & "  FROM (" & apstrSQL & ") WK_TBL "
	apstrInsSql = apstrInsSql & " GROUP BY"
	apstrInsSql = apstrInsSql & "       入出庫日"
	apstrInsSql = apstrInsSql & "     , 区分"
	apstrInsSql = apstrInsSql & "     , 区分名称"
	
	'SQL発行
	Call cfConnectDatabase
	Call cfExecSql(apstrInsSql)
	Call cfCloseDatabase
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asMakeSql_rpt(crw.asp):" & err.Description & "【SQL】" & apstrInsSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	asMakeSql_rpt = True
	
end Function
%>

<%
Sub asMakeSql_Shiire(apstrSQL)
'************************************************************************
'*  関数名　　: Sub asMakeSql_Shiire() 
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrWhere		'Where句
	const apRIREKI = 1

	'SQL------------------------------------------------------------------------------------------------------------------
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT S_仕入伝票HF.精算仕入日 AS 入出庫日" 
	apstrSQL = apstrSQL & "     , 1 AS 区分"
	apstrSQL = apstrSQL & "     , '仕入' as 区分名称"
	apstrSQL = apstrSQL & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分=1"
	apstrSQL = apstrSQL & "                THEN -S_仕入伝票MF.仕入数量"
	apstrSQL = apstrSQL & "                ELSE S_仕入伝票MF.仕入数量"
	apstrSQL = apstrSQL & "            END ) AS 数量"
	apstrSQL = apstrSQL & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分=1"
	apstrSQL = apstrSQL & "                THEN -S_仕入伝票MF.店舗仕入金額"
	apstrSQL = apstrSQL & "                ELSE S_仕入伝票MF.店舗仕入金額"
	apstrSQL = apstrSQL & "            END ) AS 金額"
	apstrSQL = apstrSQL & "  FROM (S_仕入伝票MF"
	apstrSQL = apstrSQL & " INNER JOIN S_仕入伝票HF" 
	apstrSQL = apstrSQL & "    ON (S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD)"
	apstrSQL = apstrSQL & "   AND (S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号)" 
	'経費科目在庫計上区分 = 0の場合のみ、科目CD <> 経費科目 の伝票のみ抽出
	if agintKeihiZaikoKeijoKbn = "0" then
    	apstrSQL = apstrSQL & " INNER JOIN M_科目" 
	    apstrSQL = apstrSQL & "    ON (S_仕入伝票HF.企業CD = M_科目.企業CD"
	    apstrSQL = apstrSQL & "   AND S_仕入伝票HF.科目CD = M_科目.科目CD" 
	    apstrSQL = apstrSQL & "   AND M_科目.経費区分 <> 1)" 
	end if
	apstrSQL = apstrSQL & ")"

	'WHERE句--------------------------------------------------------------------------------------------
	'企業食材CD
	apstrWhere = " Where S_仕入伝票MF.企業食材CD='" & agstrSyokuzaiCd & "'"
	'企業CD	
	apstrWhere = apstrWhere & " AND S_仕入伝票HF.企業CD=" & aglngKigyoCd
	'日付
	apstrWhere = apstrWhere & " AND S_仕入伝票HF.精算仕入日>='" & agstrDateF & "'" 
	apstrWhere = apstrWhere & " AND S_仕入伝票HF.精算仕入日<='" & agstrDateT & "'"  
	'店舗CD（指定時のみ）
	if aglngTenpoCd <> "NOSELECT" then	
		apstrWhere = apstrWhere & " AND S_仕入伝票HF.店舗CD=" & aglngTenpoCd
	end if
	'部門CD（部門別で指定時のみ）
	if agstrKensakuJoken = "1" and aglngBumonCd <> "NOSELECT" then	
		apstrWhere = apstrWhere & " AND S_仕入伝票HF.部門CD=" & aglngBumonCd
	end if	
	
	apstrSQL = apstrSQL & apstrWhere

	'GROUP BY句-----------------------------------------------------------------------------------------
	apstrSQL = apstrSQL & " GROUP BY S_仕入伝票HF.精算仕入日"

end sub
%>

<%
Sub asMakeSql_NyuSyukko(apKbnNo,apstrSQL)
'************************************************************************
'*  関数名　　: Sub asMakeSql_NyuSyukko() 
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTblNm			'対象ﾃｰﾌﾞﾙ名					
	Dim apstrWhere			'Where句
	Dim apKomokuNm_Day		'対象ﾃｰﾌﾞﾙの日付項目名
	Dim apKomokuNm_Su		'対象ﾃｰﾌﾞﾙの数量項目名
	Dim apKomokuNm_Kin		'対象ﾃｰﾌﾞﾙの金額項目名
	Dim apKbnNm
	
	const apRIREKI = 1

	select case apKbnNo
		case 2,3,6,7	'本部振替入庫・本部振替出庫・移動入庫・移動出庫
			apstrTblNm = "G_振替F"					
			apKomokuNm_Day = "振替日"
			apKomokuNm_Su = "振替数量"
			apKomokuNm_Kin = "振替金額"
		case 4,5		'売上出庫・入力出庫
			apstrTblNm = "G_出庫F"					
			apKomokuNm_Day = "出庫日"
			apKomokuNm_Su = "出庫数量"
			apKomokuNm_Kin = "出庫金額"
		case 8,9		'ﾒﾆｭｰ廃棄出庫・食材廃棄出庫
			apstrTblNm = "G_食材廃棄F"					
			apKomokuNm_Day = "廃棄日"
			apKomokuNm_Su = "廃棄数量"
			apKomokuNm_Kin = "廃棄金額"
		case 99			'棚卸出庫
			apstrTblNm = "SVG_食材入出庫明細一覧"
			apKomokuNm_Day = "棚卸日"
			apKomokuNm_Su = "棚卸出庫数"
			apKomokuNm_Kin = "棚卸出庫金額"
		case 0			'生産入庫
			apstrTblNm = "G_生産入庫F"
			apKomokuNm_Day = "生産日"
			apKomokuNm_Su = "入庫数量"
			apKomokuNm_Kin = "入庫金額"
		case 10			'生産出庫
			apstrTblNm = "G_出庫F"
			apKomokuNm_Day = "出庫日"
			apKomokuNm_Su = "出庫数量"
			apKomokuNm_Kin = "出庫金額"
	end select
	
    Select Case apKbnNo
		Case 1  '仕入入庫
		    apKbnNm = "仕入"
		Case 2  '本部振替入庫
		    apKbnNm = "本振"
		Case 3  '移動入庫
		    apKbnNm = "移動"
		Case 4  '売上出庫
		    apKbnNm = "売上"
		Case 5  '入力出庫
		    apKbnNm = "入力"
		Case 6  '本部振替出庫
		    apKbnNm = "本振"
		Case 7  '移動出庫
		    apKbnNm = "移動"
		Case 8  'ﾒﾆｭｰ廃棄出庫
		    apKbnNm = "メ廃"
		Case 9  '食材廃棄出庫
		    apKbnNm = "食廃"
		Case 99 '棚卸出庫
		    apKbnNm = "棚卸"
		Case 0,10 '生産入庫・生産出庫
		    apKbnNm = "生産"
    End Select

	'SQL------------------------------------------------------------------------------------------------------------------
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT " & apstrTblNm & "." & apKomokuNm_Day & " AS 入出庫日"
	select case apKbnNo
	case 2	'本部振替入庫
		if agintTaisyoTenpoKbn = 0 then	'選択店舗(振替先)が店舗の場合
			apstrSQL = apstrSQL & "," & apKbnNo & " AS 区分"
			apstrSQL = apstrSQL & ",'" & apKbnNm & "' AS 区分名称"
			apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") AS 数量"
		else '選択店舗(振替先)が本部・配送部門の場合
			apstrSQL = apstrSQL & ",CASE WHEN 店舗区分=0 THEN 6 ELSE 2 END AS 区分"	'振替元が店舗の場合は-本部振替出庫で出力
			apstrSQL = apstrSQL & ",'" & apKbnNm & "' AS 区分名称"	
			apstrSQL = apstrSQL & ",CASE WHEN 店舗区分=0 THEN -1 * SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") "
			apstrSQL = apstrSQL & " ELSE SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") END AS 数量"
		end if	
	case 6	'本部振替出庫
		if agintTaisyoTenpoKbn = 0 then	'選択店舗(振替元)が店舗の場合
			apstrSQL = apstrSQL & ",2 AS 区分"		'振替元が店舗の場合は本部振替入庫
			apstrSQL = apstrSQL & ",'" & apKbnNm & "' AS 区分名称"
			apstrSQL = apstrSQL & ",-1 * SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") AS 数量"
		else	'選択店舗(振替元)が本部・配送部門の場合
			apstrSQL = apstrSQL & "," & apKbnNo & " AS 区分"
			apstrSQL = apstrSQL & ",'" & apKbnNm & "' AS 区分名称"
			apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") AS 数量"
		end if
	case else 
		apstrSQL = apstrSQL & "," & apKbnNo & " AS 区分"
		apstrSQL = apstrSQL & ",'" & apKbnNm & "' AS 区分名称"
		apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Su & ") AS 数量"
	end select

	'トランデータをそのまま出力 2014.5.19 -s
	'if agintShimeFlg = apRIREKI then
	'	select case apKbnNo
	'	case 2 '本部振替入庫
	'		if agintTaisyoTenpoKbn = 0 then	'選択店舗が店舗の場合
	'			apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
	'		else
	'			apstrSQL = apstrSQL & ",CASE WHEN 店舗区分=0 THEN -1 * SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") " 
	'			apstrSQL = apstrSQL & " ELSE SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") END AS 金額"
	'		end if
	'	case 6 '本部振替出庫	
	'		if agintTaisyoTenpoKbn = 0 then	'選択店舗が店舗の場合
	'			apstrSQL = apstrSQL & ",-1 * SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
	'		else
	'			apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
	'		end if
	'	case 3,7,0,10	'移動出庫、移動入庫・生産入庫・生産出庫
	'		apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
	'	case else
	'		apstrSQL = apstrSQL & ",SUM((G_在庫履歴F." & agstrTankaNm & ")*(" & apstrTblNm & "." & apKomokuNm_Su & ")) AS 金額"
	'	end select

	'	apstrSQL = apstrSQL & " FROM (" & apstrTblNm & " INNER JOIN G_在庫履歴F ON (" & apstrTblNm & ".企業CD = G_在庫履歴F.企業CD)"
	'	apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".企業食材CD = G_在庫履歴F.企業食材CD) "
	'	select case apKbnNo
	'	case 4,5,8,9,10,0,99 	'売上出庫・入力出庫・ﾒﾆｭｰ廃棄出庫・食材廃棄出庫・棚卸出庫・生産入庫・生産出庫
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".部門CD = G_在庫履歴F.部門CD) "
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".店舗CD = G_在庫履歴F.店舗CD) "
	'	case 2,3	'本部振替入庫・移動入庫
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".振替先部門CD = G_在庫履歴F.部門CD) "
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".振替先店舗CD = G_在庫履歴F.店舗CD) "
	'	case 6,7	'本部振替出庫・移動出庫
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".振替元部門CD = G_在庫履歴F.部門CD) "
	'		apstrSQL = apstrSQL & " AND (" & apstrTblNm & ".振替元店舗CD = G_在庫履歴F.店舗CD) "
	'	end select		
	'		apstrSQL = apstrSQL & " AND (G_在庫履歴F.年月='" & agstrTaisyoYM & "'))"
	'		apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON M_店舗.企業CD = G_在庫履歴F.企業CD AND M_店舗.店舗CD = G_在庫履歴F.店舗CD "
	'else	
		select case apKbnNo
		case 2	'本部振替入庫
			if agintTaisyoTenpoKbn = 0 then	'選択店舗が店舗の場合
				apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") as 金額"
			else
				apstrSQL = apstrSQL & ",CASE WHEN 店舗区分=0 THEN -1 * SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") "
				apstrSQL = apstrSQL & " ELSE SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") END AS 金額"
			end if
		case 6	'本部振替出庫
			if agintTaisyoTenpoKbn = 0 then	'選択店舗が店舗の場合
				apstrSQL = apstrSQL & ",-1 * SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
			else
				apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
			end if
		case else
			apstrSQL = apstrSQL & ",SUM(" & apstrTblNm & "." & apKomokuNm_Kin & ") AS 金額"
		end select
		apstrSQL = apstrSQL & " FROM " & apstrTblNm
		select case apKbnNo
		case 2,3	'本部振替入庫・移動入庫
			apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON M_店舗.企業CD = " & apstrTblNm & ".企業CD AND M_店舗.店舗CD = " & apstrTblNm & ".振替元店舗CD " 
		case 6,7	'本部振替出庫・移動出庫
			apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON M_店舗.企業CD = " & apstrTblNm & ".企業CD AND M_店舗.店舗CD = " & apstrTblNm & ".振替先店舗CD " 
		case else 
			apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON M_店舗.企業CD = " & apstrTblNm & ".企業CD AND M_店舗.店舗CD = " & apstrTblNm & ".店舗CD " 
		end select
	'end if

	'WHERE句--------------------------------------------------------------------------------------------
	call asMake_WhereSql(apstrTblNm,apKomokuNm_Day,apKbnNo,apstrWhere)
	
	apstrSQL = apstrSQL & apstrWhere

	'GROUP BY句--------------------------------------------------------------------------------------------
	apstrSQL = apstrSQL & " GROUP BY " & apstrTblNm & "." & apKomokuNm_Day & ",店舗区分"

end sub
%>

<%
Sub asMake_WhereSql(apstrTblNm,apKomokuNm_Day,apKbnNo,apstrWhere)
'************************************************************************
'*  関数名　　: Sub asMake_WhereSql() 
'*  版数　　　: 001
'*  機能概要　: WHERESQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
	const apRIREKI=1 

	'企業食材CD
	apstrWhere = " Where " & apstrTblNm & ".企業食材CD='" & agstrSyokuzaiCd & "'"
	'企業CD
	apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業CD=" & aglngKigyoCd
	'日付
	apstrWhere = apstrWhere & " AND " & apstrTblNm & "." & apKomokuNm_Day & ">='" & agstrDateF & "'" 
	apstrWhere = apstrWhere & " AND " & apstrTblNm & "." & apKomokuNm_Day & "<='" & agstrDateT & "'"  
	'店舗CD（指定時のみ）
	if aglngTenpoCd <> "NOSELECT" then
		select case apKbnNo
		case 1,4,5,8,9,10,0,99
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".店舗CD=" & aglngTenpoCd
		case 2,3
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替先店舗CD=" & aglngTenpoCd
		case 6,7
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替元店舗CD=" & aglngTenpoCd
		end select
	end if

	select case apKbnNo
	case 2,3
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替元店舗CD>=0"
	case 6,7
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替先店舗CD>=0"
	end select
	
	'部門CD（部門別で指定時のみ）
	if agstrKensakuJoken = "1" and aglngBumonCd <> "NOSELECT" then	
		select case apKbnNo
		case 1,4,5,8,9,10,0,99
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".部門CD=" & aglngBumonCd
		case 2,3
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替先部門CD=" & aglngBumonCd
		case 6,7
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替元部門CD=" & aglngBumonCd
		end select 
	end if
	
	select case apKbnNo
	case 2,3
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替元部門CD>=0"
	case 6,7
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替先部門CD>=0"
	end select
		
	select case apKbnNo
	case 2,6	'本部振替入庫・本部振替出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替区分=0"
	case 3,7	'移動入庫・移動出庫	 
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".振替区分=1"
	case 4		'売上出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".出庫区分=0"
	case 5		'入力出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".出庫区分=1"
	case 8		'ﾒﾆｭｰ廃棄出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".廃棄区分=0"
	case 9		'食材廃棄出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".廃棄区分=1"
	case 10		'生産出庫
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".出庫区分=2"
	end select
	
	if apKbnNo = 99 then
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".SESSIONID='" & agstrSessionID & "'"
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".作成日時='" & agstrSysDate & "'"
	end if

	'G_振替Fからデータを取得する場合、科目cd <> 経費科目 のデータのみ抽出
	if agintKeihiZaikoKeijoKbn = "0" then
    	select case apKbnNo
	'    case 2,3,6,7
	    case 2,3	'振替先
		    apstrWhere = apstrWhere & " AND " & apstrTblNm & ".科目CD"
		    apstrWhere = apstrWhere & " IN (SELECT 科目CD FROM M_科目 WHERE 企業CD = " & aglngKigyoCd & " AND 経費区分 <> 1)"
	    case 6,7	'振替元
		    apstrWhere = apstrWhere & " AND isNUll(" & apstrTblNm & ".振替伝票番号,0)"
		    apstrWhere = apstrWhere & " NOT IN (SELECT 振替伝票番号 FROM S_振替伝票HF WHERE 企業CD = " & aglngKigyoCd & " AND 振替元科目CD"
		    apstrWhere = apstrWhere & " IN (SELECT 科目CD FROM M_科目 WHERE 企業CD = " & aglngKigyoCd & " AND 経費区分 = 1))"
	    end select
	end if

end sub
%>

<%
function afGetControlM()
'************************************************************************
'*  関数名　　: function afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: 締情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	
	agstrMZaikoFlg = 0
	
	'締年月を抽出
	'apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
	apstrSql = " SELECT 締年月,単価計算区分,ISNULL(経費科目在庫計上区分,1) FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,true)
	
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetControlM(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		if isnull(apstrData(0,0)) = true then
			agstrShimeYM_Last = format(dateadd("m",-2,agstrGetudo),"yyyy/mm")
			agstrMZaikoFlg = 1
		else
			agstrShimeYM_Last = apstrData(0,0)
		end if
		
		agintTankaKbn = apstrData(1,0)
        agintKeihiZaikoKeijoKbn = apstrData(2,0)
		
	end select
		
	afGetControlM = true

End function
%>

<%
function afGetHiduke
'************************************************************************
'*  関数名　　: function afGetHiduke()
'*  版数　　　: 001
'*  機能概要　: 対象日付編集
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintF	
	Dim apintT	
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	
	afGetHiduke = false
	
	'決算月・決算日を抽出
	apstrSql = " SELECT "
	apstrSql = apstrSql & " 決算月"
	apstrSql = apstrSql & ",決算日"
	apstrSql = apstrSql & ",年度ﾌﾗｸﾞ"
	apstrSql = apstrSql & ",月度ﾌﾗｸﾞ"
	apstrSql = apstrSql & " FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML()
		exit function
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ	
	
	call csGetGetudoDate(agstrTaisyoYM,agstrKessanD,agintGetudoFlg,agstrDateF,agstrDateT)
		
	'ﾍｯﾀﾞ
	agstrHeader = left(agstrTaisyoYM,4) & "年" & right(agstrTaisyoYM,2) & "月度" 

	agstrHeader = agstrHeader & _
				  " (" & _
				  left(agstrDateF,4) & "年" & _
			 	  mid(agstrDateF,6,2) & "月" & _
				  right("00" & agstrDateF,2) & "日" & _
				  " ～ " & _
				  left(agstrDateT,4) & "年" & _
				  mid(agstrDateT,6,2) & "月" & _
				  right(agstrDateT,2) & "日" & _
				  ")"
			  
	afGetHiduke = True

end function
%>

<%
function afGetZengetsuZan()
'************************************************************************
'*  関数名　　: function afGetZengetsuZan() 
'*  版数　　　: 001
'*  機能概要　: 前月残情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/29 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrTankaNm			'単価名
	Dim apstrTankaNm_Tana		'単価名
	Dim apstrWhere				'WHERE条件文
	Dim apstrGroup				'GROUP BY句
	Dim apstrTblNm				'ﾃｰﾌﾞﾙ名
	
	afGetZengetsuZan = false

	if agintTankaKbn = "0" then	'単価計算区分
		apstrTankaNm = "末最終仕入出庫単価"
		apstrTankaNm_Tana = "末最終仕入単価"
	else
		apstrTankaNm = "末月別総平均単価"
		apstrTankaNm_Tana = "末月別総平均単価"
	end if

	'WHERE句--------------------------------------------------------------------------------------------
	'企業食材CD
	apstrWhere = " WHERE 企業食材CD='" & agstrSyokuzaiCd & "'"
	'企業CD
	apstrWhere = apstrWhere & " AND 企業CD=" & aglngKigyoCd
	'店舗CD
	if aglngTenpoCd = "NOSELECT" then	
		apstrWhere = apstrWhere & " AND 店舗CD>=0"
	else
		apstrWhere = apstrWhere & " AND 店舗CD=" & aglngTenpoCd
	end if
	'部門CD（部門別で指定時のみ）
	if agstrKensakuJoken = "1" and aglngBumonCd <> "NOSELECT" then
		apstrWhere = apstrWhere & " AND 部門CD=" & aglngBumonCd
	else
		apstrWhere = apstrWhere & " AND 部門CD>=0"
	end if
	

	'GROUP BY句--------------------------------------------------------------------------------------------
	'店舗別または部門別で部門指定の無い場合は集計
	if agstrKensakuJoken = "0" or aglngBumonCd = "NOSELECT" then
		apstrGroup = " GROUP BY 企業食材CD"
	end if
	
	'SQL------------------------------------------------------------------------------------------------------------------
	'在庫の前月残を抽出
	if agstrShimeYM_Last>=agstrTaisyoYM  and agstrMZaikoFlg = 0 then	'締処理済みか？
		apstrTblNm = "G_在庫履歴F"
		apstrSQL = "SELECT " 
		apstrSQL = apstrSQL & "SUM(前月末棚卸数)"
		apstrSQL = apstrSQL & ",SUM((前月" & apstrTankaNm_Tana & ")*(前月末棚卸数))"
		apstrSQL = apstrSQL & ",SUM((当月" & apstrTankaNm_Tana & ")*(当月末棚卸数))"
		apstrSQL = apstrSQL & ",SUM(当月末棚卸数)"
		apstrSQL = apstrSQL & " FROM " & apstrTblNm
		apstrSQL = apstrSQL & apstrWhere
		apstrSQL = apstrSQL & " AND 年月='" & agstrTaisyoYM & "'"
		apstrSQL = apstrSQL & apstrGroup		
	else 
		apstrTblNm = "G_在庫F"
		if agstrMZaikoFlg = 1 then
		
			apstrSQL = "SELECT "
			apstrSQL = apstrSQL & "      SUM(aaa.前月末棚卸数)"
			apstrSQL = apstrSQL & "     ,SUM(aaa.前月末棚卸金額)"
			apstrSQL = apstrSQL & "     ,SUM(aaa.当月末棚卸金額)"
			apstrSQL = apstrSQL & "     ,SUM(aaa.当月末棚卸数) "
			apstrSQL = apstrSQL & " FROM ("
			apstrSQL = apstrSQL & "       SELECT "
			apstrSQL = apstrSQL & "              SUM(前月末棚卸数) AS 前月末棚卸数"
			apstrSQL = apstrSQL & "             ,SUM((前月" & apstrTankaNm_Tana & ")*(前月末棚卸数)) AS 前月末棚卸金額"
			apstrSQL = apstrSQL & "             ,SUM((当月末最終仕入単価)*"
			apstrSQL = apstrSQL & "                  (  前月末棚卸数"
			apstrSQL = apstrSQL & "                   + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月生産入庫数"
			apstrSQL = apstrSQL & "                   - 当月移動出庫数"
			apstrSQL = apstrSQL & "                   - 当月売上出庫数"
			apstrSQL = apstrSQL & "                   - 当月入力出庫数"
			apstrSQL = apstrSQL & "                   - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 当月生産出庫数"
			apstrSQL = apstrSQL & "                  )) AS 当月末棚卸金額"
			apstrSQL = apstrSQL & "             ,SUM(  前月末棚卸数"
			apstrSQL = apstrSQL & "                  + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                  + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                  + 当月移動入庫数"
			apstrSQL = apstrSQL & "                  + 当月生産入庫数"
			apstrSQL = apstrSQL & "                  - 当月移動出庫数"
			apstrSQL = apstrSQL & "                  - 当月売上出庫数"
			apstrSQL = apstrSQL & "                  - 当月入力出庫数"
			apstrSQL = apstrSQL & "                  - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                  - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                  - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                  - 当月生産出庫数"
			apstrSQL = apstrSQL & "                 ) AS 当月末棚卸数"
			apstrSQL = apstrSQL & "         FROM " & apstrTblNm 
			apstrSQL = apstrSQL & apstrWhere
			apstrSQL = apstrSQL & "          AND 年月='" & agstrTaisyoYM & "'"
			apstrSQL = apstrSQL & apstrGroup		
			apstrSQL = apstrSQL & " UNION "
			apstrSQL = apstrSQL & "       SELECT " 
			apstrSQL = apstrSQL & "              SUM(  前月末棚卸数"
			apstrSQL = apstrSQL & "                  + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                  + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                  + 当月移動入庫数"
			apstrSQL = apstrSQL & "                  + 当月生産入庫数"
			apstrSQL = apstrSQL & "                  - 当月移動出庫数"
			apstrSQL = apstrSQL & "                  - 当月売上出庫数"
			apstrSQL = apstrSQL & "                  - 当月入力出庫数"
			apstrSQL = apstrSQL & "                  - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                  - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                  - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                  - 当月生産出庫数) AS 前月末棚卸数"
			apstrSQL = apstrSQL & "             ,SUM((当月末最終仕入単価)*"
			apstrSQL = apstrSQL & "                  (  前月末棚卸数"
			apstrSQL = apstrSQL & "                   + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月生産入庫数"
			apstrSQL = apstrSQL & "                   - 当月移動出庫数"
			apstrSQL = apstrSQL & "                   - 当月売上出庫数"
			apstrSQL = apstrSQL & "                   - 当月入力出庫数"
			apstrSQL = apstrSQL & "                   - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 当月生産出庫数"
			apstrSQL = apstrSQL & "                  )) AS 前月末棚卸金額"
			apstrSQL = apstrSQL & "             ,SUM((翌月末最終仕入単価)*"
			apstrSQL = apstrSQL & "                  (  前月末棚卸数"
			apstrSQL = apstrSQL & "                   + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月生産入庫数"
			apstrSQL = apstrSQL & "                   - 当月移動出庫数"
			apstrSQL = apstrSQL & "                   - 当月売上出庫数"
			apstrSQL = apstrSQL & "                   - 当月入力出庫数"
			apstrSQL = apstrSQL & "                   - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 当月生産出庫数"
			apstrSQL = apstrSQL & "                   + 翌月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 翌月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 翌月移動入庫数"
			apstrSQL = apstrSQL & "                   + 翌月生産入庫数"
			apstrSQL = apstrSQL & "                   - 翌月移動出庫数"
			apstrSQL = apstrSQL & "                   - 翌月売上出庫数"
			apstrSQL = apstrSQL & "                   - 翌月入力出庫数"
			apstrSQL = apstrSQL & "                   - 翌月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 翌月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 翌月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 翌月生産出庫数"
			apstrSQL = apstrSQL & "                 )) AS 当月末棚卸金額"
			apstrSQL = apstrSQL & "             ,SUM(   前月末棚卸数"
			apstrSQL = apstrSQL & "                   + 当月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 当月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月移動入庫数"
			apstrSQL = apstrSQL & "                   + 当月生産入庫数"
			apstrSQL = apstrSQL & "                   - 当月移動出庫数"
			apstrSQL = apstrSQL & "                   - 当月売上出庫数"
			apstrSQL = apstrSQL & "                   - 当月入力出庫数"
			apstrSQL = apstrSQL & "                   - 当月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 当月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 当月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 当月生産出庫数"
			apstrSQL = apstrSQL & "                   + 翌月仕入入庫数"
			apstrSQL = apstrSQL & "                   + 翌月本部移動入庫数"
			apstrSQL = apstrSQL & "                   + 翌月移動入庫数"
			apstrSQL = apstrSQL & "                   + 翌月生産入庫数"
			apstrSQL = apstrSQL & "                   - 翌月移動出庫数"
			apstrSQL = apstrSQL & "                   - 翌月売上出庫数"
			apstrSQL = apstrSQL & "                   - 翌月入力出庫数"
			apstrSQL = apstrSQL & "                   - 翌月ﾒﾆｭｰ廃棄数"
			apstrSQL = apstrSQL & "                   - 翌月食材廃棄数"
			apstrSQL = apstrSQL & "                   - 翌月棚卸出庫数"
			apstrSQL = apstrSQL & "                   - 翌月生産出庫数"
			apstrSQL = apstrSQL & "                   ) AS 当月末棚卸数"
			apstrSQL = apstrSQL & "         FROM " & apstrTblNm 
			apstrSQL = apstrSQL & apstrWhere
			apstrSQL = apstrSQL & "          AND 年月='" & format(dateadd("m",-1,agstrTaisyoYM & "/01"),"yyyy/mm") & "'"
			apstrSQL = apstrSQL & apstrGroup
			apstrSQL = apstrSQL & ") as aaa"
		else
			if agstrTaisyoYM<=format(dateadd("m",1,agstrShimeYM_Last & "/01"),"yyyy/mm") then
				apstrSQL = "SELECT " 
				apstrSQL = apstrSQL & "      SUM(前月末棚卸数)"
				apstrSQL = apstrSQL & "     ,SUM((前月" & apstrTankaNm_Tana & ")*(前月末棚卸数))"
				apstrSQL = apstrSQL & "     ,SUM((当月末最終仕入単価)*"
				apstrSQL = apstrSQL & "          (  前月末棚卸数"
				apstrSQL = apstrSQL & "           + 当月仕入入庫数"
				apstrSQL = apstrSQL & "           + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "           + 当月移動入庫数"
				apstrSQL = apstrSQL & "           + 当月生産入庫数"
				apstrSQL = apstrSQL & "           - 当月移動出庫数"
				apstrSQL = apstrSQL & "           - 当月売上出庫数"
				apstrSQL = apstrSQL & "           - 当月入力出庫数"
				apstrSQL = apstrSQL & "           - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "           - 当月食材廃棄数"
				apstrSQL = apstrSQL & "           - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "           - 当月生産出庫数"
				apstrSQL = apstrSQL & "          ))"
				apstrSQL = apstrSQL & "     ,SUM(  前月末棚卸数"
				apstrSQL = apstrSQL & "          + 当月仕入入庫数"
				apstrSQL = apstrSQL & "          + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "          + 当月移動入庫数"
				apstrSQL = apstrSQL & "          + 当月生産入庫数"
				apstrSQL = apstrSQL & "          - 当月移動出庫数"
				apstrSQL = apstrSQL & "          - 当月売上出庫数"
				apstrSQL = apstrSQL & "          - 当月入力出庫数"
				apstrSQL = apstrSQL & "          - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "          - 当月食材廃棄数"
				apstrSQL = apstrSQL & "          - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "          - 当月生産出庫数"
				apstrSQL = apstrSQL & "         )"
				apstrSQL = apstrSQL & " FROM " & apstrTblNm
				apstrSQL = apstrSQL & apstrWhere
				apstrSQL = apstrSQL & "  AND 年月='" & format(agstrTaisyoYM ,"yyyy/mm") & "'"
				apstrSQL = apstrSQL & apstrGroup
			else
				apstrSQL = "SELECT " 
				apstrSQL = apstrSQL & "      SUM(  前月末棚卸数"
				apstrSQL = apstrSQL & "          + 当月仕入入庫数"
				apstrSQL = apstrSQL & "          + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "          + 当月移動入庫数"
				apstrSQL = apstrSQL & "          + 当月生産入庫数"
				apstrSQL = apstrSQL & "          - 当月移動出庫数"
				apstrSQL = apstrSQL & "          - 当月売上出庫数"
				apstrSQL = apstrSQL & "          - 当月入力出庫数"
				apstrSQL = apstrSQL & "          - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "          - 当月食材廃棄数"
				apstrSQL = apstrSQL & "          - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "          - 当月生産出庫数)"
				apstrSQL = apstrSQL & "     ,SUM((当月末最終仕入単価)*"
				apstrSQL = apstrSQL & "          (  前月末棚卸数"
				apstrSQL = apstrSQL & "           + 当月仕入入庫数"
				apstrSQL = apstrSQL & "           + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "           + 当月移動入庫数"
				apstrSQL = apstrSQL & "           + 当月生産入庫数"
				apstrSQL = apstrSQL & "           - 当月移動出庫数"
				apstrSQL = apstrSQL & "           - 当月売上出庫数"
				apstrSQL = apstrSQL & "           - 当月入力出庫数"
				apstrSQL = apstrSQL & "           - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "           - 当月食材廃棄数"
				apstrSQL = apstrSQL & "           - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "           - 当月生産出庫数"
				apstrSQL = apstrSQL & "          ))"
				apstrSQL = apstrSQL & "     ,SUM((翌月末最終仕入単価)*"
				apstrSQL = apstrSQL & "          (  前月末棚卸数"
				apstrSQL = apstrSQL & "           + 当月仕入入庫数"
				apstrSQL = apstrSQL & "           + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "           + 当月移動入庫数"
				apstrSQL = apstrSQL & "           + 当月生産入庫数"
				apstrSQL = apstrSQL & "           - 当月移動出庫数"
				apstrSQL = apstrSQL & "           - 当月売上出庫数"
				apstrSQL = apstrSQL & "           - 当月入力出庫数"
				apstrSQL = apstrSQL & "           - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "           - 当月食材廃棄数"
				apstrSQL = apstrSQL & "           - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "           - 当月生産出庫数"
				apstrSQL = apstrSQL & "           + 翌月仕入入庫数"
				apstrSQL = apstrSQL & "           + 翌月本部移動入庫数"
				apstrSQL = apstrSQL & "           + 翌月移動入庫数"
				apstrSQL = apstrSQL & "           + 翌月生産入庫数"
				apstrSQL = apstrSQL & "           - 翌月移動出庫数"
				apstrSQL = apstrSQL & "           - 翌月売上出庫数"
				apstrSQL = apstrSQL & "           - 翌月入力出庫数"
				apstrSQL = apstrSQL & "           - 翌月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "           - 翌月食材廃棄数"
				apstrSQL = apstrSQL & "           - 翌月棚卸出庫数"
				apstrSQL = apstrSQL & "           - 翌月生産出庫数"
				apstrSQL = apstrSQL & "          ))"
				apstrSQL = apstrSQL & "     ,SUM(  前月末棚卸数"
				apstrSQL = apstrSQL & "          + 当月仕入入庫数"
				apstrSQL = apstrSQL & "          + 当月本部移動入庫数"
				apstrSQL = apstrSQL & "          + 当月移動入庫数"
				apstrSQL = apstrSQL & "          + 当月生産入庫数"
				apstrSQL = apstrSQL & "          - 当月移動出庫数"
				apstrSQL = apstrSQL & "          - 当月売上出庫数"
				apstrSQL = apstrSQL & "          - 当月入力出庫数"
				apstrSQL = apstrSQL & "          - 当月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "          - 当月食材廃棄数"
				apstrSQL = apstrSQL & "          - 当月棚卸出庫数"
				apstrSQL = apstrSQL & "          - 当月生産出庫数"
				apstrSQL = apstrSQL & "          + 翌月仕入入庫数"
				apstrSQL = apstrSQL & "          + 翌月本部移動入庫数"
				apstrSQL = apstrSQL & "          + 翌月移動入庫数"
				apstrSQL = apstrSQL & "          + 翌月生産入庫数"
				apstrSQL = apstrSQL & "          - 翌月移動出庫数"
				apstrSQL = apstrSQL & "          - 翌月売上出庫数"
				apstrSQL = apstrSQL & "          - 翌月入力出庫数"
				apstrSQL = apstrSQL & "          - 翌月ﾒﾆｭｰ廃棄数"
				apstrSQL = apstrSQL & "          - 翌月食材廃棄数"
				apstrSQL = apstrSQL & "          - 翌月棚卸出庫数"
				apstrSQL = apstrSQL & "          - 翌月生産出庫数"
				apstrSQL = apstrSQL & "         )"
				apstrSQL = apstrSQL & " FROM " & apstrTblNm 
				apstrSQL = apstrSQL & apstrWhere
				apstrSQL = apstrSQL & "  AND 年月='" & format(dateadd("m",-1,agstrTaisyoYM & "/01"),"yyyy/mm") & "'"
				apstrSQL = apstrSQL & apstrGroup
			end if
		end if
	end if
	
	Select Case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,true)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetZengetsuZan(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		agZenzan_Su = 0
		agZenzan_Kin = 0
		agTouzan_Kin = 0
		agTouzan_Su = 0
		If Not IsNull(apstrData(0,0)) Then
			agZenzan_Su = apstrData(0,0)
		End If
		If Not IsNull(apstrData(1,0)) Then
			agZenzan_Kin = apstrData(1,0)
		End If
		If Not IsNull(apstrData(2,0)) Then
			agTouzan_Kin = apstrData(2,0)
		End If
		If Not IsNull(apstrData(3,0)) Then
			agTouzan_Su = apstrData(3,0)
		End If
	end select
		
	afGetZengetsuZan = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ

	afGetTenpo = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT 店舗区分,店舗名称"
	apstrSQL =  apstrSQL & " FROM M_店舗"
	apstrSQL =  apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL =  apstrSQL & " AND 店舗CD=" & aglngTenpoCd

	Select Case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,true)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		agintTaisyoTenpoKbn = cint(apstrData(0,0))
		agstrTenpoNm = apstrData(1,0)
	end select
	
	afGetTenpo = true
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT 部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	apstrSQL = apstrSQL & " AND 部門CD = " & aglngBumonCd

	select case cfGetSearchData(apstrSQL,agstrBumonNm,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetBumon(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		call asErrorHTML()
		exit function
	end select

	afGetBumon = true

End function

function afGetSyokuzai()
'************************************************************************
'*  関数名　　: function afGetSyokuzai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetSyokuzai = false
	
	'企業食材マスタからデータ取得
	apstrSQL = "SELECT 企業食材名称 "
	apstrSQL =  apstrSQL & " FROM M_企業食材 "
	apstrSQL =  apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL =  apstrSQL & " AND 企業食材CD = '" & agstrSyokuzaiCd & "'"

	select case cfGetSearchData(apstrSQL,agstrSyokuzaiNm,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetSyokuzai(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrSyokuzaiNm = "未設定"
	case SQL_SUCCESS

	end select
	
	afGetSyokuzai = true
	
End function

%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	If CInt(agintError) <> SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
	End If
	
	'エラー分別
	select case agintError
		case 1,3
			'在庫基本マスタに必要なデータが存在しませんでした。
			apstrMsg = Replace(MSG_INF006, "{0}", "在庫基本マスタ")
		case 2
			'企業マスタに必要なデータが存在しませんでした。
			apstrMsg = Replace(MSG_INF006, "{0}", "企業マスタ")
		case 4
			'店舗マスタに必要なデータが存在しませんでした。
			apstrMsg = Replace(MSG_INF006, "{0}", "店舗マスタ")
		case 5
			'部門マスタに必要なデータが存在しませんでした。
			apstrMsg = Replace(MSG_INF006, "{0}", "部門マスタ")
		case 6
			'企業食材マスタに必要なデータが存在しませんでした。
			apstrMsg = Replace(MSG_INF006, "{0}", "企業食材マスタ")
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
	<body onload="//setTimeout('csClrRPTSTATUS()',3000);">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%></strong></font>
		<p>
		<form target="RptFrame" id=form1 name=form1>
		<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asWindowClose();">
		</form>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
function afGetTanasyukko()
'************************************************************************
'*  関数名　　: function afGetTanasyukko() 
'*  版数　　　: 001
'*  機能概要　: 前月残情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ

	afGetTanasyukko = false

    'DB接続
    call cfConnectDatabase

    'オブジェクト生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PG_SVG_食材入出庫明細一覧取得"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)								'結果戻り値
		.Parameters.Append .CreateParameter("intKigyoCd",3,1,,aglngKigyoCd)					'企業CD
		.Parameters.Append .CreateParameter("intTenpoCd",3,1,,aglngTenpoCd)					'店舗CD
		.Parameters.Append .CreateParameter("vcrBumonCd",200,1,8,aglngBumonCd)				'部門CD
		.Parameters.Append .CreateParameter("vcrSyokuzaiCd",200,1,13,agstrSyokuzaiCd)		'企業食材CD
		.Parameters.Append .CreateParameter("vcrDateFrom",200,1,10,agstrDateF)				'対象期間From
		.Parameters.Append .CreateParameter("vcrDateTo",200,1,10,agstrDateT)				'対象期間To
		.Parameters.Append .CreateParameter("vcrTaisyoYM",200,1,7,agstrTaisyoYM)			'対象年月
		.Parameters.Append .CreateParameter("intTankaKbn",3,1,,agintTankaKbn)				'単価計算区分
		.Parameters.Append .CreateParameter("vcrShimeYM_Last",200,1,7,agstrShimeYM_Last)    '締年月
		.Parameters.Append .CreateParameter("intMZaikoFlg",3,1,,agstrMZaikoFlg)				'在庫締ﾌﾗｸﾞ
		.Parameters.Append .CreateParameter("intKensakuJoken",3,1,,agstrKensakuJoken)		'検索条件
		.Parameters.Append .CreateParameter("vcrSessionID",200,1,20,agstrSessionID)         'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("vcrSysDate",200,1,19,agstrSysDate)				'作成日時

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 Then
			agintError = SQL_NG
			Call csOutputLogTxt(err.number, "afGetTanasyukko(crw.asp):" & err.Description, "Error", SESSION("PROCID"))
            call asErrorHTML()
            exit function
        End If

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set apobjCommand = Nothing

	afGetTanasyukko = true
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
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVG_食材入出庫明細出力", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, True) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVG_食材入出庫明細出力"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVG_食材入出庫明細出力"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDate & "'"
	'SQL実行
	Call cfConnectDatabase
	Call cfExecSql(xSql)
	Call cfCloseDatabase
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

%>