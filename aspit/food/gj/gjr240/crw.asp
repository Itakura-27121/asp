<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = True%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp" -->
<%
'************************************************************************
'*  ファイル名		: crw.asp
'*  機能概要		: 帳票の表示
'*  備考			:
'*  更新履歴		: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*					: 2010/03/23 Ver 002 SVF化 by 鈴木
'*					: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*					: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd
	Dim apstrSysDate
	Dim agstrSessionID          'SESSIONID
	Dim agstrDateTime           '引継日時
	Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位)
	Dim asstrRadData			'出力方法(1;食材別2;店舗別3;食材単位)
	Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)

	Dim asintOrigin			    '呼出元(0;kensaku.asp1;kensakujyouken.asp)
	Dim apstrKigyoCd
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>受注予定照会</title>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(xOrigin)
{
	parent.window.opener.parent.fraCommand.afDisOff();   
	if (xOrigin==1){parent.window.opener.parent.fraKensakuJouken.afDisOff();}
}
-->
</script>
<%
	'主処理
	Call asMain
%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	Call cssetPGSTATUS_H()	
	apcntStatus = 20
	
	
	'セッション値・引継値を取得
	agstrSessionID = Request("hidSessionID")  'ｾｯｼｮﾝID
	agstrDateTime  = Request("hidDateTime")   '引継現在日時
	asstrJoken     = Request("rdbJoken")      '出力条件(1;納品日集計2;納品日単位)
	asstrRadData   = Request("rdbDisp")       '出力方法(1;食材別2;店舗別3;食材単位)
	asstrSort      = Request("rdbSort")       '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
	asintOrigin    = Request("hidOrigin")     '呼出元(0;kensaku.asp1;kensakujyouken.asp)
	apstrKigyoCd   = Trim(CStr(Request("hidKigyouCd")))
	apstrSysDate   = cfSetDatetime()
    
	'******* 進捗バー +5 *******
	Call csSetPGSTATUS_Bar(5)
	
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apintErrCd = 99
		Call asDisplayMsg()
		Exit Sub
	End If

	'操作監視履歴に開始時刻を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End if
	
	'******* 進捗バー +5 *******
	Call csSetPGSTATUS_Bar(5)
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asDisplayMsg()
		Exit Sub
	End If
	
	'帳票を出力
	If Not afOpenRpt() Then
		Call asDisplayMsg()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 002
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2009/01/20 Rev 8.12.15 新規作成  by 北原
'*				: 2010/03/23 Ver 002 SVF化 by 鈴木
'*				: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'************************************************************************
	Dim xSql
	Dim xobjSvf
	
On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	'表示条件に合わせて
    Select Case	asstrRadData
    	Case "1"	'食材別
    	
    		'==出力条件:納品日集計==
   		    If asstrJoken = "1" Then
    			xSql = xSql & "SELECT '' AS 納品日,業者食材CD,業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO, "
				xSql = xSql & "企業CD,企業名称,店舗CD,店舗名称,SUM(受注予定数量) AS 企業計数量,Left(業者食材CD + '000000000000', 13) + 業者食材名称 AS 食材キー"
    		End If
    		'==出力条件:納品日単位 出力順:納品日店舗==
    		If asstrJoken = "2" And asstrSort = "1" Then
    			xSql = xSql & "SELECT 納品日,業者食材CD,業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO, "
				xSql = xSql & "企業CD,企業名称,店舗CD,店舗名称,SUM(受注予定数量) AS 企業計数量,Left(業者食材CD + '000000000000', 13) + 業者食材名称 AS 食材キー"
    		End If
    		'==出力条件:納品日単位 出力順:店舗納品日==
    		If asstrJoken = "2" And asstrSort = "2" Then
    			xSql = xSql & "SELECT 納品日,SVJ_受注予定照会.業者食材CD,SVJ_受注予定照会.業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO, "
				xSql = xSql & "SVJ_受注予定照会.企業CD,企業名称,SVJ_受注予定照会.店舗CD,店舗名称,SUM(受注予定数量) AS 企業計数量,Left(SVJ_受注予定照会.業者食材CD + '000000000000', 13) + SVJ_受注予定照会.業者食材名称 AS 食材キー,"
				xSql = xSql & "SUM(受注予定数量) AS 納品日計数量,ISNULL(企業店舗抽出.店舗CD,0) AS 企業店舗ｷｰ"
    		End If
			xSql = xSql & ",'" & apstrLblNouhinbiDate & "' AS 日付名称"

  			xSql = xSql & "  FROM SVJ_受注予定照会"		
  			xSql = xSql & "  LEFT JOIN("
     	    xSql = xSql & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xSql = xSql & "		       , MAX(納品日) AS 納品日TO"
       	    xSql = xSql & "		       , SESSIONID"
     	    xSql = xSql & "		       , 作成日時"
 			xSql = xSql & "        FROM SVJ_受注予定照会"
 			xSql = xSql & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "         AND 作成日時  = '" & agstrDateTime & "'"
			xSql = xSql & "		  GROUP BY "
     		xSql = xSql & "		        SESSIONID"
     		xSql = xSql & "		      , 作成日時"
     		xSql = xSql & "		  )納品日抽出"
			xSql = xSql & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xSql = xSql & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
			
			'==出力条件:納品日単位 出力順:店舗納品日==
    		If asstrJoken = "2" And asstrSort = "2" Then
    		  	xSql = xSql & "  LEFT JOIN("
 				xSql = xSql & "       SELECT 業者食材CD"
				xSql = xSql & "            , 業者食材名称 "
				xSql = xSql & "            , 企業CD "
				xSql = xSql & "			   , MIN(店舗CD) AS 店舗CD"
				xSql = xSql & "		       , SESSIONID"
     			xSql = xSql & "		       , 作成日時"
				xSql = xSql & "        FROM SVJ_受注予定照会"
 				xSql = xSql & "       WHERE SESSIONID = '" & agstrSessionID & "'"
				xSql = xSql & "         AND 作成日時  = '" & agstrDateTime & "'"
				xSql = xSql & "		  GROUP BY "
     			xSql = xSql & "		        SESSIONID"
     			xSql = xSql & "		      , 作成日時"
     			xSql = xSql & "		      , 業者食材CD"
     			xSql = xSql & "		      , 業者食材名称"
     			xSql = xSql & "		      , 企業CD"
    			xSql = xSql & "		  )企業店舗抽出"
    			xSql = xSql & "	   ON SVJ_受注予定照会.SESSIONID = 企業店舗抽出.SESSIONID"
				xSql = xSql & "	  AND SVJ_受注予定照会.作成日時 = 企業店舗抽出.作成日時"
				xSql = xSql & "	  AND SVJ_受注予定照会.業者食材CD = 企業店舗抽出.業者食材CD"
				xSql = xSql & "	  AND SVJ_受注予定照会.業者食材名称 = 企業店舗抽出.業者食材名称"
				xSql = xSql & "	  AND SVJ_受注予定照会.企業CD = 企業店舗抽出.企業CD"
				xSql = xSql & "	  AND SVJ_受注予定照会.店舗CD = 企業店舗抽出.店舗CD"
    		End If
			
     	    xSql = xSql & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "'"
    		
    		'==出力条件:納品日集計==
    	    If asstrJoken = "1" Then
    	    	xSql = xSql & " GROUP BY"
     			xSql = xSql & "       業者食材CD,業者食材名称,規格,入数,発注単位,企業CD,企業名称,店舗CD,店舗名称,納品日FROM,納品日TO "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       業者食材CD,企業CD,店舗CD "
    		End If
    		'==出力条件:納品日単位 出力順:納品日店舗==
    		If asstrJoken = "2" And asstrSort = "1" Then
    	    	xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,業者食材CD,業者食材名称,規格,入数,発注単位,企業CD,企業名称,店舗CD,店舗名称,納品日FROM,納品日TO "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       納品日,業者食材CD,企業CD,店舗CD "
    	    End If
    		'==出力条件:納品日単位 出力順:店舗納品日==
    		If asstrJoken = "2" And asstrSort = "2" Then
    	    	xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,SVJ_受注予定照会.業者食材CD,SVJ_受注予定照会.業者食材名称,規格,入数,発注単位, "
     			xSql = xSql & "       SVJ_受注予定照会.企業CD,企業名称,SVJ_受注予定照会.店舗CD,店舗名称,納品日FROM,納品日TO,企業店舗抽出.店舗CD "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       SVJ_受注予定照会.業者食材CD,SVJ_受注予定照会.企業CD,SVJ_受注予定照会.店舗CD,納品日 "
    	    End If
        
        Case "2"	'店舗別
    		
    		'==出力条件:納品日集計==
     		If asstrJoken = "1" Then
     			xSql = xSql & "SELECT '' AS 納品日,業者食材CD,業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO, "
     			xSql = xSql & "企業CD,企業名称,店舗CD,店舗名称"
     		Else
     		'==出力条件:納品日単位==
     			xSql = xSql & "SELECT 納品日,業者食材CD,業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO, "
     			xSql = xSql & "企業CD,企業名称,店舗CD,店舗名称,Left(業者食材CD + '000000000000', 13) + 業者食材名称 AS 食材キー"
			End If
			xSql = xSql & ",'" & apstrLblNouhinbiDate & "' AS 日付名称"
			
			xSql = xSql & "  FROM SVJ_受注予定照会"
			xSql = xSql & "  LEFT JOIN("
     	    xSql = xSql & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xSql = xSql & "		       , MAX(納品日) AS 納品日TO"
       	    xSql = xSql & "		       , SESSIONID"
     	    xSql = xSql & "		       , 作成日時"
 			xSql = xSql & "        FROM SVJ_受注予定照会"
 			xSql = xSql & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "         AND 作成日時  = '" & agstrDateTime & "'"
			xSql = xSql & "		  GROUP BY "
     		xSql = xSql & "		        SESSIONID"
     		xSql = xSql & "		      , 作成日時"
     		xSql = xSql & "		  )納品日抽出"
			xSql = xSql & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xSql = xSql & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
     	    xSql = xSql & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "'"
			
			'==出力条件:納品日集計==
			If asstrJoken = "1" Then
				xSql = xSql & " GROUP BY"
     			xSql = xSql & "       業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO,企業CD,企業名称,店舗CD,店舗名称 "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       企業CD,店舗CD,業者食材CD "
     		End If
     		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
     			xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO,企業CD,企業名称,店舗CD,店舗名称 "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       納品日,企業CD,店舗CD,業者食材CD "
     		End If
     		'==出力条件:納品日単位 出力順:店舗納品日==
     		If asstrJoken = "2" And asstrSort = "2" Then
     			xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO,企業CD,企業名称,店舗CD,店舗名称 "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       企業CD,店舗CD,納品日,業者食材CD "
     		End If
     		'==出力条件:納品日単位 出力順:店舗食材納品日==
     		If asstrJoken = "2" And asstrSort = "3" Then
     			xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO,企業CD,企業名称,店舗CD,店舗名称 "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       企業CD,店舗CD,業者食材CD,納品日 "
     		End If
     		
     	Case "3"	'食材単位
     		
     		'==出力条件:納品日集計==
     		If asstrJoken = "1" Then
     			xSql = xSql & "SELECT '' AS 納品日"
     		Else
     		'==出力条件:納品日単位==
     			xSql = xSql & "SELECT 納品日"
			End If
			xSql = xSql & ",業者食材CD,業者食材名称,規格,入数,SUM(受注予定数量) AS 受注予定数量,発注単位,納品日FROM,納品日TO"
			xSql = xSql & ",'" & apstrLblNouhinbiDate & "' AS 日付名称"
			
			xSql = xSql & "  FROM SVJ_受注予定照会"
			xSql = xSql & "  LEFT JOIN("
     	    xSql = xSql & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xSql = xSql & "		       , MAX(納品日) AS 納品日TO"
       	    xSql = xSql & "		       , SESSIONID"
     	    xSql = xSql & "		       , 作成日時"
 			xSql = xSql & "        FROM SVJ_受注予定照会"
 			xSql = xSql & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "         AND 作成日時  = '" & agstrDateTime & "'"
			xSql = xSql & "		  GROUP BY "
     		xSql = xSql & "		        SESSIONID"
     		xSql = xSql & "		      , 作成日時"
     		xSql = xSql & "		  )納品日抽出"
			xSql = xSql & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xSql = xSql & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
     	    xSql = xSql & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "'"
			
			'==出力条件:納品日集計==
			If asstrJoken = "1" Then
				xSql = xSql & " GROUP BY"
     			xSql = xSql & "       業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       業者食材CD "
     		Else
     		'==出力条件:納品日単位==    		
     			xSql = xSql & " GROUP BY"
     			xSql = xSql & "       納品日,業者食材CD,業者食材名称,規格,入数,発注単位,納品日FROM,納品日TO "
     			xSql = xSql & " ORDER BY "
     			xSql = xSql & "       納品日,業者食材CD "
     		End If
    End Select 
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr240")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'******* 進捗バー +5 *******
	Call csSetPGSTATUS_Bar(5)
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case	asstrRadData
    	
    	Case "1" '食材別
    		'==出力条件:納品日単位 出力順:店舗納品日==
    		If asstrJoken = "2" And asstrSort = "2" Then
    			xobjSvf.pLayoutFileName = "gjr240_4.xml"
    		Else
    		'==出力条件:納品日集計 または 出力条件:納品日単位 出力順:納品日店舗==	
    			xobjSvf.pLayoutFileName = "gjr240_2.xml"
    		End If
    	
    	Case "2" '店舗別
    		'==出力条件:納品日単位 出力順:店舗納品日==
    		If asstrJoken = "2" And asstrSort = "2" Then
    			xobjSvf.pLayoutFileName = "gjr240_5.xml"
    		
    		'==出力条件:納品日単位 出力順:店舗食材納品日==	
    		Elseif  asstrJoken = "2" And asstrSort = "3" Then
    			xobjSvf.pLayoutFileName = "gjr240_6.xml"
    		
    		'==出力条件:納品日集計 または 出力条件:納品日単位 出力順:納品日店舗==
    		Else
    			xobjSvf.pLayoutFileName = "gjr240_3.xml"
    		End If
    	
    	Case "3" '食材単位
    		xobjSvf.pLayoutFileName = "gjr240_1.xml"
    End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		If asintOrigin = "0" Then
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afExecute(11);")
		Else
			Call SendActiveXHTML_PDF(True, "opener.parent.fraKensakuJouken.asCrwWindowOpen();")
		End If
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>


<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
	Dim xMsg
	
	If apintErrCd <> 99 Then
		' 異常終了時は操作監視履歴を書き込まない
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了時刻を記録
			Call cfSrchWriteendLog(False, apstrSysDate)
		End If
	End If
		
	'******* 進捗バー 終了 *******
	Call cssetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 999
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<script language="javascript">
<!--
	ajPrevOn(<%=asintOrigin%>);
//-->
</script>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><% = xMsg%></strong></font>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>