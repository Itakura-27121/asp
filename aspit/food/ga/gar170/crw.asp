<%@ Language=VBScript %>
<% option explicit%>

<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴        : 2010/03/10 Rev 10.3.10 gar510/crw.aspより移行
'*                                           帳票SVF対応、FCｼﾞｰ機能、SVR機能  by 後藤
'************************************************************************
%>

<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->	<% 'ログ出力ファイル %>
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
<%
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrTenpoData			'店舗選択(地区,業態)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrDateF				'明細対象期間FROM
Dim apstrDateT				'明細対象期間TO
Dim apstrDateF_F			'明細対象期間FROM(日付)
Dim apstrDateF_T			'明細対象期間FROM_To(日付)
Dim apstrDateT_F			'明細対象期間TO_From(日付)
Dim apstrDateT_T			'明細対象期間TO(日付)
Dim apstrHeader				'対象期間ヘッダ
Dim apGokeiFlg				'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
Dim apRankA					'Aランク
Dim apRankB					'Bランク
Dim apGyotai				'業態CD

'2010/03/10:ADD-Start
Dim apstrKigyoCd			'企業CD
Dim apstrTenpoCd			'店舗CD
Dim apstrKigyoKbn			'企業区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
'2010/03/10:ADD-End


'検索条件
Dim apintJyoken				'検索条件
Dim apintPrevTani			'ﾌﾟﾚﾋﾞｭｰ単位
Dim apintSort				'ｿｰﾄ順
Dim apintYearF				'対象年FROM
Dim apintMonthF				'対象月FROM
Dim apintDateF				'対象日FROM
Dim apintYearT				'対象年TO
Dim apintMonthT				'対象月TO
Dim apintDateT				'対象日TO
Dim apDataFlg				'データ有無
Dim apSelRank				'選択ﾗﾝｸ

	call asMain
	call cfCloseDatabase
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/10 Ver 001 版数を001とする  by 山村
'*            : 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'************************************************************************
Dim xTaisyoKigyo()	'表示対象企業
Dim xCnt			'INDEX
Dim xIdx			'INDEX
Dim xResult			'検索結果
Dim xSql			'SQL

Dim xWk_DateF_F
Dim xWk_DateT_T
Dim xWk_RankA
Dim xWk_RankB
Dim xTotalFlg

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	apDataFlg = false

	'----------------------------------------------
	'　セッション値　取得
	'----------------------------------------------
	apstrKigyoCd	 = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分

	'引継企業CD
'	if Request("hidFcKbn")<>"0" then
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "1" Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	'FROM
	apintYearF = Request("TaisyoFrom_Year")		'年
	apintMonthF = Request("TaisyoFrom_Month")	'月
	apintDateF = Request("TaisyoFrom_Day")		'日
	'TO 
	apintYearT = Request("TaisyoTo_Year")		'年
	apintMonthT = Request("TaisyoTo_Month")		'月
	apintDateT = Request("TaisyoTo_Day")		'日

	apstrSelKigyoCd	= Request("selKigyoList")		'企業CD
	apintSort       = Request("rdoSort")			'ｿｰﾄ順
	apintPrevTani   = Request("rdoPrevTani")		'表示単位
	apSelRank  = Request("selRankList")				'選択ﾗﾝｸ
	apintJyoken     = Request("rdoJyoken")			'検索条件
	
	'選択店舗ｾｯﾄ
	apstrTenpoData	= Request("selTenpoList")

	if left(apstrTenpoData,8)<>"NOSELECT" then
		xTotalFlg = false
	else
		xTotalFlg = True
	end if

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
		if cfConnectDatabase = false then exit sub

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if
	
	'表示対象企業取得(企業単位)
'	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
'    if apFcOwnerKigyoCd<>"" then
'		xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'	end if
'	if left(apstrTenpoData,8)<>"NOSELECT" then
'		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
'	end if
'	if apstrSelKigyoCd<>"0" then
'	'選択企業あり
'		xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
'	end if
'	xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
'	xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
'	if apstrSelKigyoCd<>"0" then
'	'選択企業あり
'		xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
'	end if

	Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
	Case "0" 	'通常機能の場合
		If left(apstrTenpoData,8)<>"NOSELECT" Then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		End If
		If apstrSelKigyoCd<>"0" Then
		'選択企業あり
			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
		End If
		xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
		If apstrSelKigyoCd<>"0" Then
		'選択企業あり
			xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
		End If
	Case "1"	'FCｼﾞｰ機能の場合
			xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			If left(apstrTenpoData,8)<>"NOSELECT" Then
				'店舗選択ありの場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+"
				xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
			End If
	Case "3"	'SVR機能の場合
			'SVR機能の場合
			If left(apstrTenpoData,8)<>"NOSELECT" Then
				'店舗選択ありの場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+"
				xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & apstrKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
			xSql = xSql & " GROUP BY 企業CD) M_SVR担当店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_SVR担当店舗.企業CD"
	End Select
		
	xSql = xSql & " INNER JOIN M_売上基本"
	xSql = xSql & " ON  M_店舗.企業CD=M_売上基本.企業CD"
	xSql = xSql & " LEFT JOIN M_売上業態基本"
	xSql = xSql & " ON  M_店舗.企業CD=M_売上業態基本.企業CD"
	xSql = xSql & " AND M_店舗.業態CD=M_売上業態基本.業態CD"
	
	xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A,M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B,M_店舗.業態CD"
	xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'対象企業分ループ
	for xIdx=0 to xCnt-1	

		'◆ メイン処理 ◆
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apRankA = xTaisyoKigyo(6,xIdx)				'Aランク
		apRankB = xTaisyoKigyo(7,xIdx)				'Bランク
		apGyotai = xTaisyoKigyo(8,xIdx)				'業態CD
		
		'対象日付・累積日付を取得
		if Not(afGetHiduke()) then exit sub

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'対象範囲比較
		if xWk_DateF_F<>apstrDateF_F and xWk_DateF_F<>"" then
			xTotalFlg=false
		end if
		if xWk_DateT_T<>apstrDateT_T and xWk_DateT_T<>"" then
			xTotalFlg=false
		end if
		if xWk_RankA<>cstr(apRankA) and xWk_RankA<>"" then
			xTotalFlg=false
		end if
		if xWk_RankB<>cstr(apRankB) and xWk_RankB<>"" then
			xTotalFlg=false
		end if
	
		'WK作成
		if Not(asWkCreate()) then	
			call asErrorHTML(99)
			exit sub
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		xWk_DateF_F=apstrDateF_F
		xWk_DateT_T=apstrDateT_T
		xWk_RankA=cstr(apRankA)
		xWk_RankB=cstr(apRankB)

	next

	if (xTotalFlg) then
		if Not(afTotalSQL) then
			call asErrorHTML(99)
			exit sub
		end if
	end if
	
	if Not(afCreateABCD) then
		exit sub
	end if
	
	'全データの順位設定
	if Not(afUpdateABCD) then
		exit sub
	end if
	
	if Not(apDataFlg) then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if
			
	'帳票出力処理(SVF)
	if Not(afOpenReportHTML) then
		exit sub
	end if

end sub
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
'*  更新履歴　: 2004/07/09 Ver 001 版数を001とする  by 山村
'*            : 2006/09/01 Rev6.9.1 ﾜｰｸﾃｰﾌﾞﾙの最新版に対応していなかった不具合に対応 by 安倍
'*            : 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'************************************************************************
Dim xSql

On Error Resume Next
	
	afTotalSQL = false

	'ﾒﾆｭｰ部門別の総合計
	xSql = " INSERT INTO SVA_ABC分析 "
'	xSql = xSql & " SELECT SVA_ABC分析.SESSIONID,WA_FCABC分析.作成日時,'99999999999999',99999999,'',99999,'',9999,'',0"
	xSql = xSql & " SELECT SVA_ABC分析.SESSIONID,SVA_ABC分析.作成日時"
	xSql = xSql & ",99999999"	'企業CD
	xSql = xSql & ",99999999"	'企業CDL
	xSql = xSql & ",''"			'企業名称L
	xSql = xSql & ",99999"		'店舗CD
	xSql = xSql & ",''"			'店舗名称
	xSql = xSql & ",9999"		'地区業態CD
	xSql = xSql & ",''"			'地区業態名称
	xSql = xSql & ",0"			'天候
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ部門Key,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	xSql = xSql & ",SUM(数量),SUM(売価金額),SUM(原価金額),SUM(粗利),WK_全店計.合計数量,WK_全店計.合計売価,WK_全店計.合計原価,WK_全店計.合計粗利"
	xSql = xSql & ", 0, 0, 0, 0 "	'総合計数量,総合計金額,総合計原価,総合計粗利
	xSql = xSql & ",RANKA,RANKB,対象期間F,対象期間T"
	xSql = xSql & ", 0, 0, 0, 0, 0, '' "
	xSql = xSql & ",''"			'企業名称R
	xSql = xSql & ", 0"			'順位
	xSql = xSql & " FROM SVA_ABC分析"
	xSql = xSql & " LEFT JOIN (SELECT SESSIONID,作成日時,SUM(数量) 合計数量,SUM(売価金額) 合計売価,SUM(原価金額) 合計原価,SUM(粗利) 合計粗利"
	xSql = xSql & "            FROM SVA_ABC分析"
	xSql = xSql & "            WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "              AND 作成日時='" & apstrSystemDate & "'"
	xSql = xSql & "            GROUP BY SESSIONID,作成日時"
	xSql = xSql & "            ) WK_全店計"
	xSql = xSql & "   ON SVA_ABC分析.SESSIONID=WK_全店計.SESSIONID"
	xSql = xSql & "  AND SVA_ABC分析.作成日時=WK_全店計.作成日時"
	xSql = xSql & " WHERE SVA_ABC分析.SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND SVA_ABC分析.作成日時='" & apstrSystemDate & "'"
	xSql = xSql & " GROUP BY SVA_ABC分析.SESSIONID,SVA_ABC分析.作成日時,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ部門Key"
	xSql = xSql & "         ,WK_全店計.合計売価,WK_全店計.合計数量,WK_全店計.合計原価,WK_全店計.合計粗利,RANKA,RANKB,対象期間F,対象期間T"
	
	objconn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
		exit function
	end if
	
	afTotalSQL = True

end function
%>

<%
function afCreateABCD
'************************************************************************
'*  関数名　　: Function afCreateABCD() 
'*  版数　　　: 001
'*  機能概要　: ABCD用WK作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/09 Ver 001 版数を001とする  by 山村
'*            : 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTaisyoKigyo()
Dim xIdx
Dim xTemp
Dim xCalcSuryoRank
Dim xCalcArariRank

on error resume next
	
	afCreateABCD=false
	
	'抽出用数量ﾗﾝｸ文字列
	xCalcSuryoRank = "ROUND((数量累計/合計数量*100),1)"
	'抽出用粗利ﾗﾝｸ文字列
	xCalcArariRank = "ROUND((SUM(IsNull(TBL_粗利構成比.粗利,0))/合計粗利*100),1)"
	
	xSql = " SELECT 企業CD,店舗CD FROM SVA_ABC分析 WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSystemDate & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number,"afCreateABCD(crw.asp):" & err.Description, "Error", "gar170")
		call asErrorHTML(99)
		exit function
	end select	

	for xIdx=0 to xCnt-1

		xSql = " INSERT INTO SVA_ABCD分析"
		xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSystemDate & "'"
		xSql = xSql & ",WK_数量累計.企業CD,WK_数量累計.企業CDL,WK_数量累計.企業名称L,WK_数量累計.企業名称R,WK_数量累計.店舗CD,WK_数量累計.店舗名称"
		xSql = xSql & ",天候,WK_数量累計.ﾒﾆｭｰ部門CD,WK_数量累計.ﾒﾆｭｰCD,WK_数量累計.ﾒﾆｭｰ名称,WK_数量累計.数量,WK_数量累計.売価金額,WK_数量累計.原価金額,WK_数量累計.粗利"
'		xSql = xSql & ",ROUND((数量累計/合計数量*100),1) AS 数量ﾗﾝｸ,ROUND((SUM(IsNull(TBL_粗利構成比.粗利,0))/合計粗利*100),1) AS 粗利ﾗﾝｸ"
		xSql = xSql & "," & xCalcSuryoRank & " AS 数量ﾗﾝｸ," & xCalcArariRank & " AS 粗利ﾗﾝｸ"
		xSql = xSql & ",WK_数量累計.RANKA,WK_数量累計.RANKB,WK_数量累計.対象期間F,WK_数量累計.対象期間T"
		xSql = xSql & ",CASE WHEN " & xCalcSuryoRank & "<=RANKA AND " & xCalcArariRank & "<=RANKA THEN 'A'"
		xSql = xSql & "      WHEN " & xCalcSuryoRank & ">RANKB AND " & xCalcArariRank & "<=RANKA THEN 'B'"
		xSql = xSql & "      WHEN " & xCalcSuryoRank & "<=RANKA AND " & xCalcArariRank & ">RANKB THEN 'C'"
		xSql = xSql & "      WHEN " & xCalcSuryoRank & ">RANKB AND " & xCalcArariRank & ">RANKB THEN 'D'"
		xSql = xSql & "      ELSE '' END AS ABCDﾗﾝｸ"
		xSql = xSql & ",ROW_NUMBER() OVER(ORDER BY WK_数量累計.企業CD,WK_数量累計.店舗CD,WK_数量累計.ﾒﾆｭｰCD,WK_数量累計.ﾒﾆｭｰ名称,WK_数量累計.ﾒﾆｭｰ部門CD) AS 順位 "
	
		xSql = xSql & " FROM "
		xSql = xSql & " (SELECT SVA_ABC分析.企業CD,SVA_ABC分析.企業CDL,SVA_ABC分析.企業名称L,SVA_ABC分析.企業名称R,SVA_ABC分析.店舗CD,SVA_ABC分析.店舗名称,SVA_ABC分析.天候"
		xSql = xSql & "        ,SVA_ABC分析.ﾒﾆｭｰ部門CD,SVA_ABC分析.ﾒﾆｭｰCD,SVA_ABC分析.ﾒﾆｭｰ名称" 
		xSql = xSql & "        ,SVA_ABC分析.数量,SVA_ABC分析.合計数量,SVA_ABC分析.粗利,SVA_ABC分析.合計粗利"
		xSql = xSql & "        ,SVA_ABC分析.売価金額,SVA_ABC分析.原価金額,SUM(IsNull(TBL_数量構成比.数量,0)) 数量累計 "
		xSql = xSql & "        ,SVA_ABC分析.RANKA,SVA_ABC分析.RANKB,SVA_ABC分析.対象期間F,SVA_ABC分析.対象期間T "
		xSql = xSql & "  FROM SVA_ABC分析"
		
		'数量累計(サブクエリ)
		xSql = xSql & "    LEFT JOIN" 
		xSql = xSql & "    (SELECT 企業CD,店舗CD,店舗名称,数量,粗利,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称 FROM SVA_ABC分析 WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSystemDate & "' AND 企業CD=" & xTaisyoKigyo(0,xIdx) & " AND 店舗CD=" & xTaisyoKigyo(1,xIdx) & ") TBL_数量構成比"
		xSql = xSql & "    ON   SVA_ABC分析.企業CD=TBL_数量構成比.企業CD"
		xSql = xSql & "    AND  SVA_ABC分析.店舗CD=TBL_数量構成比.店舗CD"
		xSql = xSql & "    AND (SVA_ABC分析.数量<TBL_数量構成比.数量 "
		xSql = xSql & "    OR  (SVA_ABC分析.数量=TBL_数量構成比.数量 AND SVA_ABC分析.粗利<TBL_数量構成比.粗利)"
		xSql = xSql & "    OR  (SVA_ABC分析.数量=TBL_数量構成比.数量 AND SVA_ABC分析.粗利=TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD>TBL_数量構成比.ﾒﾆｭｰ部門CD)"
		xSql = xSql & "    OR  (SVA_ABC分析.数量=TBL_数量構成比.数量 AND SVA_ABC分析.粗利=TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD=TBL_数量構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD>TBL_数量構成比.ﾒﾆｭｰCD)"
		xSql = xSql & "    OR  (SVA_ABC分析.数量=TBL_数量構成比.数量 AND SVA_ABC分析.粗利=TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD=TBL_数量構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD=TBL_数量構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称>TBL_数量構成比.ﾒﾆｭｰ名称))"
		
		xSql = xSql & "  WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSystemDate & "'"
		xSql = xSql & "   AND SVA_ABC分析.企業CD=" & xTaisyoKigyo(0,xIdx) & " AND SVA_ABC分析.店舗CD=" & xTaisyoKigyo(1,xIdx) 
		xSql = xSql & "  GROUP BY SVA_ABC分析.企業CD,SVA_ABC分析.企業CDL,SVA_ABC分析.企業名称L,SVA_ABC分析.企業名称R,SVA_ABC分析.店舗CD,SVA_ABC分析.店舗名称"
		xSql = xSql & "		     ,SVA_ABC分析.天候,SVA_ABC分析.ﾒﾆｭｰ部門CD,SVA_ABC分析.ﾒﾆｭｰCD,SVA_ABC分析.ﾒﾆｭｰ名称"
		xSql = xSql & "		     ,SVA_ABC分析.数量,SVA_ABC分析.合計数量,SVA_ABC分析.粗利,SVA_ABC分析.合計粗利,SVA_ABC分析.売価金額,SVA_ABC分析.原価金額"
		xSql = xSql & "          ,SVA_ABC分析.RANKA,SVA_ABC分析.RANKB,SVA_ABC分析.対象期間F,SVA_ABC分析.対象期間T"
		xSql = xSql & " ) WK_数量累計 "
		
		'粗利構成比(サブクエリ)
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "  (SELECT 企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,粗利 FROM SVA_ABC分析 WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSystemDate & "' AND 企業CD=" & xTaisyoKigyo(0,xIdx) & " AND 店舗CD=" & xTaisyoKigyo(1,xIdx) & ") TBL_粗利構成比"
		xSql = xSql & "  ON   WK_数量累計.企業CD=TBL_粗利構成比.企業CD"
		xSql = xSql & "  AND  WK_数量累計.店舗CD=TBL_粗利構成比.店舗CD"
		xSql = xSql & "  AND (WK_数量累計.粗利<TBL_粗利構成比.粗利"
		xSql = xSql & "  OR  (WK_数量累計.粗利=TBL_粗利構成比.粗利 AND WK_数量累計.数量<TBL_粗利構成比.数量)"
		xSql = xSql & "  OR  (WK_数量累計.粗利=TBL_粗利構成比.粗利 AND WK_数量累計.数量=TBL_粗利構成比.数量 AND WK_数量累計.ﾒﾆｭｰ部門CD>TBL_粗利構成比.ﾒﾆｭｰ部門CD)"
		xSql = xSql & "  OR  (WK_数量累計.粗利=TBL_粗利構成比.粗利 AND WK_数量累計.数量=TBL_粗利構成比.数量 AND WK_数量累計.ﾒﾆｭｰ部門CD=TBL_粗利構成比.ﾒﾆｭｰ部門CD AND WK_数量累計.ﾒﾆｭｰCD>TBL_粗利構成比.ﾒﾆｭｰCD)"
		xSql = xSql & "  OR  (WK_数量累計.粗利=TBL_粗利構成比.粗利 AND WK_数量累計.数量=TBL_粗利構成比.数量 AND WK_数量累計.ﾒﾆｭｰ部門CD=TBL_粗利構成比.ﾒﾆｭｰ部門CD AND WK_数量累計.ﾒﾆｭｰCD=TBL_粗利構成比.ﾒﾆｭｰCD AND WK_数量累計.ﾒﾆｭｰ名称>TBL_粗利構成比.ﾒﾆｭｰ名称))"
		
		xSql = xSql & " GROUP BY WK_数量累計.企業CD,WK_数量累計.企業CDL,WK_数量累計.企業名称L,WK_数量累計.企業名称R,WK_数量累計.店舗CD,WK_数量累計.店舗名称"
		xSql = xSql & "         ,天候,WK_数量累計.売価金額,WK_数量累計.原価金額, WK_数量累計.数量累計,合計数量,合計粗利"
		xSql = xSql & "         ,WK_数量累計.数量,WK_数量累計.粗利,WK_数量累計.ﾒﾆｭｰCD,WK_数量累計.ﾒﾆｭｰ名称,WK_数量累計.ﾒﾆｭｰ部門CD"
		xSql = xSql & "         ,WK_数量累計.RANKA,WK_数量累計.RANKB,WK_数量累計.対象期間F,WK_数量累計.対象期間T"
	
		xTemp=0
		objconn.execute xSql,xTemp
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
		if err<>0 then
			Call csOutputLogTxt(err.number, "afCreateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
			call asErrorHTML(99)
			exit function
		end if	
			
		if xTemp<>0 then
			apDataFlg=true
		end if

	next
	
	afCreateABCD = true
	
end function
%>

<%
Function afUpdateABCD
'************************************************************************
'*  関数名　　: Function afUpdateABCD() 
'*  版数　　　: 001
'*  機能概要　: ABCD用WKTBL更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'*            : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xIdx
Dim xTemp
Dim xTempData()
Dim xOrderBy

On Error Resume Next
	
	afUpdateABCD=False

	If CInt(apintSort)=1 Then
		xOrderBy = "ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ,粗利 DESC ,数量 DESC"
	Else
		xOrderBy = "ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ DESC,粗利 ,数量"
	End If

	xSql = "SELECT SESSIONID,作成日時,企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD"
	xSql = xSql & " FROM SVA_ABCD分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " AND ABCDﾗﾝｸ <> '' "		'ABCD分析対象データのみ抽出
	xSql = xSql & xOrderBy
	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afUpdateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
		Exit Function
	End select

	Dim xTmpKigyoCd
	Dim xTmpTenpoCd
	Dim xJuni
	xTmpKigyoCd = 0
	xTmpTenpoCd = 0
	xJuni = 0
	
	For xIdx=0 To xCnt-1
		If CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
			OR CLng(xTmpTenpoCd) <> CLng(xTempData(3,xIdx)) Then
			xTmpKigyoCd = xTempData(2,xIdx)
			xTmpTenpoCd = xTempData(3,xIdx)
			xJuni = 0
		End If
		'順位
		xJuni = xJuni + 1

		'順位を更新
		xSql = "UPDATE SVA_ABCD分析 SET "
		xSql = xSql & " 順位 = " & xJuni
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
		xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)
		xSql = xSql & " AND 店舗CD = " & xTempData(3,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰCD = '" & xTempData(4,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ名称 = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ部門CD = " & xTempData(6,xIdx)

		objConn.execute xSql,xTemp
			
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
			Call asErrorHTML(99)
			Exit Function
		End If
			
		If xTemp<>1 Then
			Call csOutputLogTxt(0, "afUpdateABCD(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error","gar170")
			Call asErrorHTML(99)
			Exit Function
		End If
	Next

	afUpdateABCD=True

End Function
%>


<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
'*            : 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'************************************************************************
Dim xKessanM			'決算月
Dim xChkFrom			'月度（年度）チェック用日付FROM
Dim xChkTo				'月度（年度）チェック用日付TO
Dim xDateF_F			'明細対象期間FROM(日付)
Dim xDateF_T			'明細対象期間FROM_To(日付)
Dim xDateT_F			'明細対象期間TO_From(日付)
Dim xDateT_T			'明細対象期間TO(日付)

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
		apstrHeader = "対象年   ： " & Left(apstrDateF,4) & "年度" & _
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
		apstrHeader = "対象月   ： " & _
				      Left(apstrDateF,4) & "年" & _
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

		xChkFrom = cfChangeNengetudo(apstrDateF,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		xChkTo = cfChangeNengetudo(apstrDateT,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		
		'対象期間ヘッダ
		'FROM～TOが同じ日は、曜日も表示する
		if apstrDateF = apstrDateT then
			apstrHeader = "対象日   ： " & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(apstrDateF)
		else
			apstrHeader = "対象日   ： " & _
						  Left(apstrDateF,4) & "年" & _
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
Function asWkCreate()
'************************************************************************
'*  関数名　　: Sub asWkCreate()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
'*            : 2006/09/01 Rev6.9.1 ﾜｰｸﾃｰﾌﾞﾙの最新版に対応していなかった不具合に対応 by 安倍
'*            : 2010/03/10 Rev 10.3.10 帳票SVF対応、FCｼﾞｰ機能、SVR機能  by 後藤
'************************************************************************
Dim xSql				'SQL
Dim xTblNm				'ﾃｰﾌﾞﾙ名(日別 or 月別)
Dim xWhereDate			
Dim xFCKey		
Dim xSelTblNm			'ﾃｰﾌﾞﾙ名(地区 or 業態)
Dim xTenpoMSQL			'対象店舗絞込みｻﾌﾞｸｴﾘ
Dim xCnt				'更新結果
Dim xstrJoinSql			'帳票表示設定取得用:結合SQL
Dim xstritemKigyoCD_L	'帳票表示設定取得用:企業CDL
Dim xstritemKigyoNM_L	'帳票表示設定取得用:企業名称L
Dim xstrItemKigyoDisp_R	'帳票表示設定取得用:企業R
Dim xstrItemTenpoNM		'帳票表示設定取得用:店舗名称

On error Resume next

	asWkCreate = False
	
	xCnt=0

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_ﾒﾆｭｰ", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar170")
		Exit Function
	End If
	

'一時データ保管としてWA_FCABC売上Fを使用

	'検索条件によって使用ﾌｧｲﾙを変更する
	if cint(apintJyoken)=3 then
		xTblNm = "A_日別ﾒﾆｭｰF"
		xWhereDate ="売上日"
	else
		xTblNm = "A_月別ﾒﾆｭｰF"
		if cint(apintJyoken)=1 then
			xWhereDate ="売上年度"
		else
			xWhereDate ="売上年月"
		end if
	end if	
	
'	xFCKey = "CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ.店舗CD),4))"
	
	'店舗絞込み(ｻﾌﾞｸｴﾘ)
    xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 店舗区分=0"
'    if apFcOwnerKigyoCd<>"" then
'		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'	end if
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
	 	'通常機能の場合
		if left(apstrTenpoData,8)<>"NOSELECT" and  apstrTenpoData<>"" then
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		end if
	Else	
	 	'FCｼﾞｰ・FCｻﾞｰ・SVR
		if left(apstrTenpoData,8)<>"NOSELECT" and  apstrTenpoData<>"" then
			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		end if
	End If
'	if cint(apintTenpoTan)=4 then
'		if Request("selKigyoList")<>"0" then
'			xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & Request("selKigyoList") 
'		end if
'	else
		xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & apstrSelKigyoCd 
'	end if
	
	if clng(apGyotai)<>0 then
		xTenpoMSQL = xTenpoMSQL & " AND 業態CD=" & apGyotai & ") WK_店舗 "
	else
		xTenpoMSQL = xTenpoMSQL & " AND Not 業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")) WK_店舗"
	end if
	
	xSql = "INSERT INTO SVA_ABC分析"
'SELECT

'	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSystemDate & "'" & "," & xFCKey
	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSystemDate & "'"
	xSql = xSql & "," & apstrSelKigyoCd & " AS 企業CD "
	xSql = xSql & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & ",WK_ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "," & xstrItemTenpoNM & " 店舗名称 "
	xSql = xSql & ",0,''"	'地区業態

	if cint(apintJyoken)=3 and apstrDateF=apstrDateT then
		xSql = xSql & ",WK_天候.天候"
	else
		xSql = xSql & ",0 天候"
	end if
	xSql = xSql & ",WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称,WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key"
	xSql = xSql & ",ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,売価金額,原価金額,粗利"
	xSql = xSql & ",WK_合計.数量計,WK_合計.売価計,WK_合計.原価計,WK_合計.粗利計"
	xSql = xSql & ", 0, 0, 0, 0 "	'総合計数量,総合計金額,総合計原価,総合計粗利
	xSql = xSql & "," & apRankA & "," & apRankB & ",'" & apstrDateF_F & "','" & apstrDateT_T & "'"
	xSql = xSql & ", 0, 0, 0 ,0 ,0, '' "
	xSql = xSql & ", " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & ", 0 "	'順位
'FROM
	xSql = xSql & " FROM (SELECT WK_店舗.企業CD,WK_店舗.店舗CD,WK_店舗.店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
	xSql = xSql & ",SUM(原価金額) 原価金額,SUM(売価金額)-SUM(原価金額) 粗利,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	xSql = xSql & ",ﾒﾆｭｰ部門CD,'' ﾒﾆｭｰ部門名称,'0' ﾒﾆｭｰ部門Key"
	xSql = xSql & " FROM " & xTblNm
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xTblNm & ".企業CD=WK_店舗.企業CD"
	xSql = xSql & " AND " & xTblNm & ".店舗CD=WK_店舗.店舗CD"
	xSql = xSql & " WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	xSql = xSql & " AND 数量<>0"
	xSql = xSql & " GROUP BY WK_店舗.企業CD,WK_店舗.店舗CD,WK_店舗.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD) WK_ﾒﾆｭｰ"
'JOIN(天候)	
	if cint(apintJyoken)=3 and apstrDateF=apstrDateT then
		xSql = xSql & " LEFT JOIN (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,天候 FROM A_日別売上F"
		xSql = xSql & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & " ON  A_日別売上F.企業CD=WK_店舗.企業CD"
		xSql = xSql & " AND A_日別売上F.店舗CD=WK_店舗.店舗CD"
		xSql = xSql & " WHERE 売上日='" & apstrDateF & "') WK_天候"
		xSql = xSql & " ON  WK_ﾒﾆｭｰ.企業CD=WK_天候.企業CD"
		xSql = xSql & " AND WK_ﾒﾆｭｰ.店舗CD=WK_天候.店舗CD"
	end if
'JOIN(売上計)	
	xSql = xSql & " LEFT JOIN (SELECT WK_店舗.企業CD,WK_店舗.店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
	xSql = xSql & ",SUM(原価金額) 原価計,SUM(売価金額)-SUM(原価金額) 粗利計"
	xSql = xSql & ",'0' ﾒﾆｭｰ部門Key"

	xSql = xSql & " FROM " & xTblNm
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xTblNm & ".企業CD=WK_店舗.企業CD"
	xSql = xSql & " AND " & xTblNm & ".店舗CD=WK_店舗.店舗CD"
	xSql = xSql & " WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	xSql = xSql & " GROUP BY WK_店舗.企業CD,WK_店舗.店舗CD"
	xSql = xSql & " ) WK_合計"
	xSql = xSql & " ON  WK_ﾒﾆｭｰ.企業CD=WK_合計.企業CD"
	xSql = xSql & " AND WK_ﾒﾆｭｰ.店舗CD=WK_合計.店舗CD"
	xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key=WK_合計.ﾒﾆｭｰ部門Key"
'JOIN(企業CDL、企業名称L、企業名称R)
	xSql = xSql & xstrJoinSql
	
	objConn.commandTimeout = 120
	objConn.execute xSql,xCnt
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
		exit function
	end if
	

	asWkCreate = true

end function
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
'*            : 2010/03/10 Rev 10.3.10 SVF化対応※fOpenReportHTML() に移行 by 後藤
'************************************************************************
Dim xSql

	afOpenRpt = false

	xSql = "SELECT WA_FCABCD分析.*"
	xSql = xSql & ",CASE WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ<=RANKA THEN 'A'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ<=RANKA THEN 'B'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ>RANKB THEN 'C'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ>RANKB THEN 'D'"
	xSql = xSql & "      ELSE '' END ABCDﾗﾝｸ"
	xSql = xSql & " FROM WA_FCABCD分析 WITH (NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "' "
	xSql = xSql & " AND CASE WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ<=RANKA THEN 'A'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ<=RANKA THEN 'B'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ>RANKB THEN 'C'"
	xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ>RANKB THEN 'D'"
	xSql = xSql & "      ELSE '' END <>''"
	if apSelRank<>"NOSELECT" then
		xSql = xSql & " AND CASE WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ<=RANKA THEN 'A'"
		xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ<=RANKA THEN 'B'"
		xSql = xSql & "      WHEN 数量ﾗﾝｸ<=RANKA AND 粗利ﾗﾝｸ>RANKB THEN 'C'"
		xSql = xSql & "      WHEN 数量ﾗﾝｸ>RANKB AND 粗利ﾗﾝｸ>RANKB THEN 'D'"
		xSql = xSql & "      ELSE '' END ='" & apSelRank & "'"
	end if
	if cint(apintSort)=1 then
		xSql = xSql & " ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ,粗利 DESC ,数量 DESC"
	else
		xSql = xSql & " ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ DESC,粗利 ,数量"
	end if
	

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GAR510 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_GAR170)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・表示単位・SQL・合計SQL・各項目合計値・各ランク)
	rptServer.PagePtn             = Request("hidPage")
	rptServer.DatePtn             = Request("hidDate")
	rptServer.timePtn             = Request("hidTime")
	rptServer.SessionId           = SESSION.SessionID
	rptServer.gar170_KigyoCD      = apFcOwnerKigyoCd
	rptServer.gar170_KigyoNM      = Session("wk_ComName")
	rptServer.gar170_Taisyobi     = apstrHeader
	rptServer.gar170_Sort         = apintSort
	rptServer.SQL                 = xSql
		
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSystemDate)
	end if

	if rptServer.nodata = true then
		call asErrorHTML(SQL_DATA_NONE)
	else

		fName = rptServer.FileName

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
		If  bRunSuccess = true Then ' 成功
			'ActiveX Controlのコードを作成します。
			Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
				
		Else '<!-- rptServer.RunReport() 失敗 -->
				
			Call SendRunReportError()
		End If
	end if
							
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Rev 10.3.10 SVF化対応 by 後藤
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT SVA_ABCD分析.*"
	xSql = xSql & ",'" & apstrHeader & "'  AS 対象期間"
	xSql = xSql & "," & apintSort & "     AS ｿｰﾄ"
	'改ページキー
	xSql = xSql & ",CASE WHEN 企業CD=99999999 AND 店舗CD=99999 THEN 99999999999999"
	xSql = xSql & " ELSE "
	xSql = xSql & "      RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
	xSql = xSql & "    + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)"
	xSql = xSql & " END  AS 改ページキー"

	xSql = xSql & "  FROM SVA_ABCD分析 WITH (NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " AND ABCDﾗﾝｸ <> ''"
	if apSelRank<>"NOSELECT" then
		xSql = xSql & " AND ABCDﾗﾝｸ ='" & apSelRank & "'"
	end if
	if cint(apintSort)=1 then
		xSql = xSql & " ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ,粗利 DESC ,数量 DESC"
	else
		xSql = xSql & " ORDER BY 企業CD,店舗CD,ABCDﾗﾝｸ DESC,粗利 ,数量"
	end if
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afOpenReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar170")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar170.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then	
		If Right(Trim(CStr(SESSION("PROCID"))), 1) = "1" Then
		 	'FCｼﾞｰの場合
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(1);")
		Else	
		 	'通常機能・SVR
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
		End If
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenReportHTML = True
End Function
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
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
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
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case SQL_DATA_DEL
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case 3
		xMsg = "売上基本マスタに必要なデータが存在しませんでした"
	case 4
		xMsg = "対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください"
	case 5
		xMsg = "ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください"
	case else
		xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	'HTML作成
%>
<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
