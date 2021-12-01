<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード実行
'*  備考        :
'*  更新履歴    : 2006/08/03 Rev 6.8.3 新規作成　By 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_StyleSheet %>">
<title>ダウンロードデータ作成中</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
function ajDisable()
{
	parent.opener.frmDL.btnDL[0].disabled=false;
	parent.opener.frmDL.btnDL[1].disabled=false;
}
//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時
Dim apstrCsvNm					'DLファイル名

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	
Sub asMain()

	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")
	apstrWkTime=Request("hidWkTime")
	apstrCsvNm=Replace(Replace(Request("txtDLName"),"'",""),"""","")
	if apstrCsvNm="" then
		apstrCsvNm=format(now,"yyyymmdd") & format(now,"hhnnss")
	end if
	select case cint(apintPhase)
	case 1
		if Not(asMakeDLSQL()) then exit sub
		if Not(afExeKick()) then exit sub
		call asLoopHTML
	case 2
		if Not(afChkFile()) then exit sub
	case 3
		if Not(afCSVDL()) then exit sub
	end select
	
end sub


function asMakeDLSQL
'************************************************************************
'*  関数名　　: asMakeDLSQL
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'*            : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 & バグ修正 by tamura
'************************************************************************
Dim xResultFlg
Dim xCnt
Dim xField()
Dim xSum
Dim	xIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim xGroup
Dim xSql
Dim xLoopCnt
Dim xAvg
Dim xFlg
Dim xWhere
Dim xJoin
Dim xDLKoumoku
Dim xBumon
Dim xOrder
Dim xKigyoItemCheck
Dim xKikanFromItemCheck

	on error resume next
	
	asMakeDLSQL=false
	
	apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= 'VH_食材出数予測DL' " & _
		   "AND dbo.syscolumns.colorder IN (" & Request("chkKoumoku") & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	xResultFlg = cfMkArraySearchData(xSql,xCnt,xField,false)
	if xResultFlg <> SQL_SUCCESS then
		exit function
	end if
	xSum = Split(Request("hidSum"),",")
	xAvg = Split(Request("hidAvg"),",")
	'SQL文作成
	xSql = ""
	xGroup = ""
	xIdx = 0
	xKigyoItemCheck = 0
	xKikanFromItemCheck = 0
	
	Do until xIdx > xCnt - 1
		if xSql <> "" then
			xSql = xSql & ","
		end if
		xFlg=0
		if Request("hidSum")<>"" then
			for xLoopCnt=0 to ubound(xSum)
				if cint(xSum(xLoopCnt))=cint(xField(1,xIdx)) then
				'集計項目
					xSql = xSql & "SUM(" & xField(0,xIdx) & ")"
					xFlg=1
					exit for
				end if
			next
		end if
		if Request("hidAvg")<>"" then
			for xLoopCnt=0 to ubound(xAvg)
				if cint(xAvg(xLoopCnt))=cint(xField(1,xIdx)) then
				'集計項目
					select case Request("rdoAvg")
					case 0
						exit for
					case 1
						xSql = xSql & "AVG(" & xField(0,xIdx) & ")"
					case 2
						xSql = xSql & "MAX(" & xField(0,xIdx) & ")"
					case 3
						xSql = xSql & "MIN(" & xField(0,xIdx) & ")"
					end select
					xFlg=1
					exit for
				end if
			next
		end if
		if xFlg<>1 then
			xSql = xSql & xField(0,xIdx)
			
			if xGroup <> "" then
				xGroup= xGroup & ","
			end if
			xGroup = xGroup & xField(0,xIdx)
		end if
		xDLKoumoku= xDLKoumoku & "," & xField(0,xIdx)
		
		'ダウンロード項目に企業CDがチェックされているか判断
		if xField(0,xIdx) = "企業CD" then
			xKigyoItemCheck = 1
		end if
		'ダウンロード項目に期間FROMがチェックされているか判断
		if xField(0,xIdx) = "期間FROM" then
			xKikanFromItemCheck = 1
		end if
		
		xIdx = xIdx + 1
	loop
	
	if xGroup<>"" then
		xGroup = " GROUP BY " & xGroup 
		if xKigyoItemCheck = 0 then
			xGroup = xGroup & " ,企業CD "
		end if
		if xKikanFromItemCheck = 0 then
			xGroup = xGroup & " ,期間FROM "
		end if
	end if
	
	'検索条件
	'日付
	xWhere = " AND ((期間FROM>='" & request("hidFromTaisyo") & "'"
	xWhere = xWhere & " AND 期間FROM<='" & request("hidToTaisyo") & "')"
	xWhere = xWhere & " OR (期間TO>='" & request("hidFromTaisyo") & "'"
	xWhere = xWhere &  " AND 期間TO<='" & request("hidToTaisyo") & "'))"
	
	'地区
	if left(request("selChiku"),8)<>"NOSELECT" then
		xWhere = xWhere &  " AND 地区CD IN (" & request("selChiku") & ")"
	end if
	'業態
	if left(request("selGyotai"),8)<>"NOSELECT" then
		xWhere = xWhere &  " AND 業態CD IN (" & request("selGyotai") & ")"
	end if
	'店舗
	if left(request("selTenpo"),8)<>"NOSELECT" then
		xWhere = xWhere &  " AND 店舗CD IN (" & request("selTenpo") & ")"
	end if
	'部門
	if left(request("selBumon"),8)<>"NOSELECT" then
		xBumon = Split(Request("selBumon"),",")
		xWhere = xWhere &  " AND LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称 IN ("
		for xIdx=0 to ubound(xBumon)
			if xIdx<>0 then
				xWhere = xWhere & ","
			end if
			xWhere = xWhere & "'" & Trim(xBumon(xIdx)) & "'"
		next
		xWhere = xWhere & ")"
	end if
	'仕入先CD
	if left(request("selShiire"),8)<>"NOSELECT" then
		xWhere = xWhere &  " AND 仕入先CD IN (" & request("selShiire") & ")"
	end if
	'分類CD
	if left(request("selDBunrui"),8)<>"NOSELECT" then
		xWhere = xWhere &  " AND CONVERT(varchar,大分類CD)+RIGHT('000'+CONVERT(varchar,中分類CD),4) IN (" & request("selDBunrui") & ")"
	end if
	'ﾒﾆｭｰCDFrom
	if request("txtMenuFrom")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰCD >='" & request("txtMenuFrom") & "'"
	end if
	'ﾒﾆｭｰCDTo
	if request("txtMenuTo")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰCD <='" & request("txtMenuTo") & "'"
	end if
	'ﾒﾆｭｰ名称
	if request("txtMenuNm")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰ名称 LIKE '%" & request("txtMenuNm") & "%'"
	end if
	'食材CDFrom
	if request("txtSyokuFrom")<>"" then
		xWhere = xWhere &  " AND 企業食材CD >='" & request("txtSyokuFrom") & "'"
	end if
	'食材CDTo
	if request("txtSyokuTo")<>"" then
		xWhere = xWhere &  " AND 企業食材CD <='" & request("txtSyokuTo") & "'"
	end if
	'食材名称
	if request("txtSyokuNm")<>"" then
		xWhere = xWhere &  " AND 企業食材名称 LIKE '%" & request("txtSyokuNm") & "%'"
	end if
	'基本食材CDFrom
	if request("txtBSyokuFrom")<>"" then
		xWhere = xWhere &  " AND 基本食材CD >='" & request("txtBSyokuFrom") & "'"
	end if
	'基本食材CDTo
	if request("txtBSyokuTo")<>"" then
		xWhere = xWhere &  " AND 基本食材CD <='" & request("txtBSyokuTo") & "'"
	end if
	'基本食材名称
	if request("txtBSyokuNm")<>"" then
		xWhere = xWhere &  " AND 基本食材名称 LIKE '%" & request("txtBSyokuNm") & "%'"
	end if
	'ﾒﾆｭｰ開始日From
	if request("hidFromMenuF")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰ開始日 >='" & request("hidFromMenuF") & "'"
	end if
	'ﾒﾆｭｰ開始日To
	if request("hidToMenuF")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰ開始日 <='" & request("hidToMenuF") & "'"
	end if
	'ﾒﾆｭｰ終了日From
	if request("hidFromMenuT")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰ終了日 >='" & request("hidFromMenuT") & "'"
	end if
	'ﾒﾆｭｰ終了日To
	if request("hidToMenuT")<>"" then
		xWhere = xWhere &  " AND ﾒﾆｭｰ終了日 <='" & request("hidToMenuT") & "'"
	end if
	xJoin = ""
	if left(request("selMBunrui1"),8)<>"NOSELECT" or left(request("selMBunrui2"),8)<>"NOSELECT" then
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD0,KeyCD 店舗CD0,ﾒﾆｭｰCD ﾒﾆｭｰCD0,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND Key区分=1 GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_店舗分類" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_店舗分類.企業CD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.店舗CD=WK_店舗分類.店舗CD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_店舗分類.ﾒﾆｭｰCD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_店舗分類.Key区分"
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD0,KeyCD 業態CD0,ﾒﾆｭｰCD ﾒﾆｭｰCD0,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND Key区分=0 GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_業態分類" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_業態分類.企業CD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.店舗CD=WK_業態分類.業態CD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_業態分類.ﾒﾆｭｰCD0"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_業態分類.Key区分"
	end if
	if left(request("selMBunrui1"),8)<>"NOSELECT" then
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD1,KeyCD 店舗CD1,ﾒﾆｭｰCD ﾒﾆｭｰCD1,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=1 AND Key区分=1 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui1") & ")"
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_店舗分類1" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_店舗分類1.企業CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.店舗CD=WK_店舗分類1.店舗CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_店舗分類1.ﾒﾆｭｰCD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_店舗分類1.Key区分"
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD1,KeyCD 業態CD1,ﾒﾆｭｰCD ﾒﾆｭｰCD1,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=1 AND Key区分=0 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui1") & ")" 
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_業態分類1" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_業態分類1.企業CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業態CD=WK_業態分類1.業態CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_業態分類1.ﾒﾆｭｰCD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_業態分類1.Key区分"
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD1,KeyCD 業態CD1,ﾒﾆｭｰCD ﾒﾆｭｰCD1 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=1 AND Key区分=2 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui1") & ")" 
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_共通分類1" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_共通分類1.企業CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業態CD=WK_共通分類1.業態CD1"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_共通分類1.ﾒﾆｭｰCD1"
		
		xWhere = xWhere & " AND CASE WHEN WK_店舗分類.ﾒﾆｭｰCD0 Is Null"
		xWhere = xWhere & " THEN CASE WHEN WK_業態分類.ﾒﾆｭｰCD0 Is Null THEN WK_共通分類1.ﾒﾆｭｰCD1 ELSE WK_業態分類1.ﾒﾆｭｰCD1 END"
		xWhere = xWhere & " ELSE WK_店舗分類1.ﾒﾆｭｰCD1 END Is Not Null"
	end if
	if left(request("selMBunrui2"),8)<>"NOSELECT" then
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD2,KeyCD 店舗CD2,ﾒﾆｭｰCD ﾒﾆｭｰCD2,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=2 AND Key区分=1 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui2") & ")"
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_店舗分類2" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_店舗分類2.企業CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.店舗CD=WK_店舗分類2.店舗CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_店舗分類2.ﾒﾆｭｰCD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_店舗分類2.Key区分"
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD2,KeyCD 業態CD2,ﾒﾆｭｰCD ﾒﾆｭｰCD2,Key区分 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=2 AND Key区分=0 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui2") & ")" 
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_業態分類2" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_業態分類2.企業CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業態CD=WK_業態分類2.業態CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_業態分類2.ﾒﾆｭｰCD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業店区分=WK_業態分類2.Key区分"
		xJoin = xJoin & " LEFT JOIN (SELECT 企業CD 企業CD2,KeyCD 業態CD2,ﾒﾆｭｰCD ﾒﾆｭｰCD2 FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD= " & aplngKigyoCd
		xJoin = xJoin & "          AND ﾒﾆｭｰ分類区分=2 AND Key区分=2 AND ﾒﾆｭｰ分類CD IN (" & request("selMBunrui2") & ")" 
		xJoin = xJoin & "          GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD,Key区分) WK_共通分類2" 
		xJoin = xJoin & "   ON VH_食材出数予測DL.企業CD=WK_共通分類2.企業CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.業態CD=WK_共通分類2.業態CD2"
		xJoin = xJoin & "  AND VH_食材出数予測DL.ﾒﾆｭｰCD=WK_共通分類2.ﾒﾆｭｰCD2"
		
		xWhere = xWhere & " AND CASE WHEN WK_店舗分類.ﾒﾆｭｰCD0 Is Null"
		xWhere = xWhere & " THEN CASE WHEN WK_業態分類.ﾒﾆｭｰCD0 Is Null THEN WK_共通分類2.ﾒﾆｭｰCD2 ELSE WK_業態分類2.ﾒﾆｭｰCD2 END"
		xWhere = xWhere & " ELSE WK_店舗分類2.ﾒﾆｭｰCD2 END Is Not Null"
	end if
	
	'SQL
	xSql = "SELECT " & xSql & " FROM VH_食材出数予測DL " & xJoin

	xSql = replace(xSql,"'","$")
	
	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES " & _
		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "',0)"
	objConn.execute xStr

	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
Dim xOrderBy
Dim xMinCol	
Dim xLoop

	xOrder = Split(Request("txtOrder"),",")
	for xLoopCnt=0 to 6
		if Trim(xOrder(xLoopCnt))="" then xOrder(xLoopCnt)="99"
	next
	for xLoop=0 to 6
		xMinCol=0
		for xLoopCnt=0 to 6
			if cint(xOrder(xMinCol))>cint(xOrder(xLoopCnt)) then
				xMinCol=xLoopCnt
			end if
		next
		if cint(xOrder(xMinCol))<>99 then
			select case xMinCol
			case 0
				xOrderBy = xOrderBy & ",業態CD"
			case 1
				xOrderBy = xOrderBy & ",地区CD"
			case 2
				xOrderBy = xOrderBy & ",店舗CD"
			case 3
				xOrderBy = xOrderBy & ",部門CD"
			case 4
				xOrderBy = xOrderBy & ",ﾒﾆｭｰCD"
			case 5
				xOrderBy = xOrderBy & ",基本食材CD"
			case 6
				xOrderBy = xOrderBy & ",企業食材CD"
			end select
		end if
		xOrder(xMinCol)="999"
	next
	
	xSql = " WHERE 企業CD = " & aplngKigyoCd & xWhere & xGroup
	xSql = xSql & " ORDER BY 企業CD" & xOrderBy & ",期間FROM"
	
	xSql = replace(xSql,"'","$")
	
	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES " & _
		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "',1)"
	
	objConn.execute xStr

	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
	
	asMakeDLSQL=true
	
end function

function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick 
'*  版数　　　: 001
'*  機能概要　: Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand	

	On error resume next
	
	afExeKick = false
	
	xCommand = right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime					'更新日付

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE		
	Set wshShell=Nothing
	
	afExeKick = true
	
end function

function afChkFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: exe処理が終了したかどうか確認する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = false
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ WHERE SESSIONID = '" & apstrSession & "' AND 作成日時 = '" & Request("hidWkTime") & "'"
	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asErrorHTML(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	end select
	select case cint(xTemp(0,0))
	case 0
		call asLoopHTML
	case else
		call asErrorHTML(cint(xTemp(0,0)))
	end select
	
	afChkFile = true
	
end function

function afCSVDL()
'************************************************************************
'*  関数名　　: afCSVDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=ccur(apstrSession) & Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrCsvNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afCSVDL = false
		call asErrorHTML(3)
		exit function
	end if
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	
	afCSVDL = true
	
end function

Sub asLoopHTML()
'************************************************************************
'*  関数名      : asLoopHTML 
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/10/06 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&amp;hidWkTime=<%=apstrWkTime%>&amp;txtDLName=<%=apstrCsvNm%>">
	<table height="100%" width="100%"><tr valign="middle"><td align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr height="40px" valign="middle" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red"><b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b></font>
			</td></tr>
		</table>
	</td></tr>
	</table>
</body>
<%
end Sub

Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
	case 3
		xMsg = "対象データがありませんでした"
	case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります。<br>条件を絞り込んで再度実行してください"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
		<br><br>
		<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
		<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
			<input type="hidden" name="txtDLName" value="<%=apstrCsvNm%>">
		</form>
	</td></tr>
	</table>
	
	</center>

</body>
</html>
	
<%
end sub
%>
