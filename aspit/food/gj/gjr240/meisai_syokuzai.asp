<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名		: meisai_syokuzai.asp
'*  機能概要		: 食材詳細情報を表示
'*  備考			:
'*  更新履歴		: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*					: 2010/03/23 Ver 002 SVF化 by 鈴木
'*					: 2010/06/07 Rev 10.6.7 検索条件の追加による修正  by 西野
'*					: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*                  : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>受注予定照会</TITLE>
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>

<%	
	'変数宣言
	Dim agstrSessionID          'SESSIONID
	Dim agstrDateTime           '引継日時
	Dim agstrNouhinbi           '納品日From 
	Dim agstrNouhinbiTo         '納品日To 
	Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位) 
	Dim asstrRadData			'出力方法(1;食材別2;店舗別3;食材単位)
	Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
	
	'ﾍﾟｰｼﾞ遷移
	Dim apintRcdNum				'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	Dim agstrTblData()			'検索結果ﾃﾞｰﾀ
	Dim aglngTotalData			'検索ﾃﾞｰﾀ総数
	Dim agblnResultFlg			'検索結果ﾌﾗｸﾞ
	Dim apintKensakuHoukou      '検索方向
	Dim apintHyojiKensu         '表示件数
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	
	'定数
	'全ﾊﾟﾀｰﾝ共通
	Const COL_NOUHINBI     = 0  '納品日
	Const COL_YOUBI        = 1  '曜日
	Const COL_SYOKUZAICD   = 2  '食材ｺｰﾄﾞ
	Const COL_SYOKUZAINM   = 3  '食材名称
	Const COL_KIKAKU       = 4  '規格
	Const COL_IRISUU       = 5  '入数
	Const COL_YOTEISURYOU  = 6  '受注予定数量
	Const COL_TANI         = 7  '発注単位
	
	'出力方法:食材別店舗情報・出力方法:店舗別食材情報で使用
	Const COL_KIGYOUCD     = 8  '企業ｺｰﾄﾞ
	Const COL_KIGYOUNM     = 9  '企業名称
	Const COL_TENPOCD      = 10 '店舗ｺｰﾄﾞ
	Const COL_TENPONM      = 11 '店舗名称
	
	'出力方法:食材別店舗情報かつ(出力条件:納品日集計 または 出力条件:納品日単位 出力順:納品日店舗)で使用
	Const COL_KIGYOUKEI    = 12 '企業計
	Const COL_SOUGOUKEI    = 13 '総合計
	Const COL_TENPOSU      = 16 '店舗数
	
	'出力方法:食材別店舗情報かつ(出力条件:納品日単位 出力順:店舗納品日)で使用
	Const COL_TENPOKEI      = 16   '店舗計
	Const COL_TENPONOHINBISU  = 17 '店舗納品日数
	Const COL_TENPONOHINBIKEI = 18 '店舗納品日合計
	
	'出力方法:店舗別食材情報で使用
	Const COL_KIGYOUTENPO  = 12 '企業店舗CD
	
	'出力方法:店舗別食材情報かつ(出力条件:納品日単位 出力順:店舗食材納品日)で使用
	Const COL_NOHINBIKEI   = 15 '納品日計
		
	'ﾒｲﾝ
	Call asMain

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
			
	'ﾌｨｰﾙﾄﾞ設定
	agstrSessionID  = Request("hidSessionID")		'SESSIONID
	agstrDateTime	= Request("hidDateTime")		'引継日時
	asstrJoken      = Request("rdbJoken")           '出力条件 
	asstrRadData    = Request("rdbDisp")			'出力方法(1;食材別2;店舗別3;食材単位)	
	asstrSort       = Request("rdbSort")            '出力順 
	apintHyojiKensu = Request("selKensuList")       '表示件数
	apintRcdNum     = clng(Request("hidRcdNumber")) '検索開始レコード位置設定
	If Request("hidKensakuHoukou") = "" Then        '検索方向
		apintKensakuHoukou = 0
	Else
		apintKensakuHoukou = Request("hidKensakuHoukou")
	End If
	
	'表示ﾃﾞｰﾀ取得
	If afGetData() = False Then
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Exit Sub
	End If
	
	'画面表示
	Call asEditHTML
	
	'javascript書出
	Call asJavascript()
	
	'データベース接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名		: Function afGetData()
'*  版数		: 002
'*  機能概要	: ﾜｰｸﾃｰﾌﾞﾙより表示ﾃﾞｰﾀ取得
'*  引数		: 無し
'*  戻り値		: True:取得成功、False:失敗
'*  備考		:
'*				: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*				: 2010/03/23 Ver 002 SVF化 by 鈴木
'*              : 2010/06/07 Rev 10.6.7 検索条件の追加による修正  by 西野
'************************************************************************	
On Error Resume Next

	afGetData = False
		
	'表示条件に合わせてSQL文作成
	xStr = ""
    Select Case	asstrRadData
    	Case "1"	'食材別
    		
  			'==出力条件:納品日集計==
    	    if asstrJoken = "1" Then
    			xStr = xStr & "SELECT"
    			xStr = xStr & "       '' AS 納品日"
    			xStr = xStr & "		, '' AS 曜日"
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
    			xStr = xStr & "     , SVJ_受注予定照会.規格"
    			xStr = xStr & "     , SVJ_受注予定照会.入数"
    			xStr = xStr & "     , SUM(受注予定数量)"
    			xStr = xStr & "     , 発注単位"
    			xStr = xStr & "     , SVJ_受注予定照会.企業CD"
    			xStr = xStr & "     , 企業名称"
    			xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
    			xStr = xStr & "     , 店舗名称"
    			xStr = xStr & "     , 企業合計"
    			xStr = xStr & "     , TBL_総合計.総合計"
    			xStr = xStr & "     , 納品日FROM "
    			xStr = xStr & "     , 納品日TO "
    			xStr = xStr & "     , 0 AS 店舗数 "
       	    End If
    		
    		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
     		    xStr = xStr & "SELECT"
    			xStr = xStr & "		  SVJ_受注予定照会.納品日"
    			xStr = xStr & "		, 曜日"
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
    			xStr = xStr & "     , SVJ_受注予定照会.規格"
    			xStr = xStr & "     , SVJ_受注予定照会.入数"
    			xStr = xStr & "     , SUM(受注予定数量)"
    			xStr = xStr & "     , 発注単位"
    			xStr = xStr & "     , SVJ_受注予定照会.企業CD"
    			xStr = xStr & "     , 企業名称"
    			xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
    			xStr = xStr & "     , 店舗名称"
    			xStr = xStr & "     , 企業合計"
    			xStr = xStr & "     , TBL_総合計.総合計"
    			xStr = xStr & "     , 納品日FROM "
    			xStr = xStr & "     , 納品日TO "
    			xStr = xStr & "     , 0 AS 店舗数 "
    	    End If
    		'==出力条件:納品日単位 出力順:店舗納品日==
     		If asstrJoken = "2" And asstrSort = "2" Then
     			xStr = xStr & "SELECT"
     			xStr = xStr & "		  SVJ_受注予定照会.納品日"
    			xStr = xStr & "		, 曜日"   
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
    			xStr = xStr & "     , SVJ_受注予定照会.規格"
    			xStr = xStr & "     , SVJ_受注予定照会.入数"
    			xStr = xStr & "     , 受注予定数量"
    			xStr = xStr & "     , 発注単位"
    			xStr = xStr & "     , SVJ_受注予定照会.企業CD"
    			xStr = xStr & "     , 企業名称"
    			xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
    			xStr = xStr & "     , 店舗名称"
    			xStr = xStr & "     , 企業合計"
    			xStr = xStr & "     , TBL_総合計.総合計"
    			xStr = xStr & "     , 納品日FROM "
    			xStr = xStr & "     , 納品日TO "
    			xStr = xStr & "     , 店舗合計"
    			xStr = xStr & "     , 0 AS 店舗納品日数 "
    			xStr = xStr & "     , 0 AS 店舗納品日合計 "
    		End If
    		
  			xStr = xStr & "  FROM SVJ_受注予定照会"
  			xStr = xStr & "  LEFT JOIN "
  			xStr = xStr & "	      (SELECT SESSIONID"
  			xStr = xStr & "             , 作成日時"
  			xStr = xStr & "             , 業者食材CD"
  			xStr = xStr & "             , 業者食材名称"
  			xStr = xStr & "             , 規格"
  			xStr = xStr & "             , 入数"
  			xStr = xStr & "             , SUM(受注予定数量) AS 総合計"
    		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
    			xStr = xStr & "			, 納品日"
    	    End If   			
    	    xStr = xStr & "          FROM SVJ_受注予定照会"
  			xStr = xStr & "         WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "           AND 作成日時  = '" & agstrDateTime & "'"
			xStr = xStr & "		    GROUP BY "
     		xStr = xStr & "		          SESSIONID"
     		xStr = xStr & "             , 作成日時"
  			xStr = xStr & "             , 業者食材CD"
  			xStr = xStr & "             , 業者食材名称"
  			xStr = xStr & "             , 規格"
  			xStr = xStr & "             , 入数"
    		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
    			xStr = xStr & "			, 納品日"
    	    End If 			
    	    xStr = xStr & "		  ) TBL_総合計"
			xStr = xStr & "    ON SVJ_受注予定照会.SESSIONID    = TBL_総合計.SESSIONID"
			xStr = xStr & "   AND SVJ_受注予定照会.作成日時     = TBL_総合計.作成日時"
			xStr = xStr & "   AND SVJ_受注予定照会.業者食材CD   = TBL_総合計.業者食材CD"
			xStr = xStr & "   AND SVJ_受注予定照会.業者食材名称 = TBL_総合計.業者食材名称"	
			xStr = xStr & "   AND SVJ_受注予定照会.規格         = TBL_総合計.規格"
			xStr = xStr & "   AND SVJ_受注予定照会.入数         = TBL_総合計.入数"
    		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
				xStr = xStr & "   AND SVJ_受注予定照会.納品日   = TBL_総合計.納品日"
    	    End If 			
		  	xStr = xStr & "  LEFT JOIN "
  			xStr = xStr & "       (SELECT SESSIONID"
  			xStr = xStr & "             , 作成日時"
  			xStr = xStr & "             , 業者食材CD"
  			xStr = xStr & "             , 業者食材名称"
  			xStr = xStr & "             , 規格"
  			xStr = xStr & "             , 入数"
  			xStr = xStr & "             , 企業CD"
  			xStr = xStr & "             , SUM(受注予定数量) AS 企業合計"
     		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
    			xStr = xStr & "			, 納品日"
    	    End If			
  			xStr = xStr & "          FROM SVJ_受注予定照会"
  			xStr = xStr & "         WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "           AND 作成日時  = '" & agstrDateTime & "'"
			xStr = xStr & "		    GROUP BY "
     		xStr = xStr & "               SESSIONID"
     		xStr = xStr & "             , 作成日時"
     		xStr = xStr & "             , 業者食材CD"
     		xStr = xStr & "             , 業者食材名称"
     		xStr = xStr & "             , 規格"
     		xStr = xStr & "             , 入数"
     		xStr = xStr & "             , 企業CD "
     		'==出力条件:納品日単位 出力順:納品日店舗==
     		If asstrJoken = "2" And asstrSort = "1" Then
    			xStr = xStr & "			, 納品日"
    	    End If
			xStr = xStr & "       ) TBL_企業合計"
			xStr = xStr & "    ON SVJ_受注予定照会.SESSIONID    = TBL_企業合計.SESSIONID"
			xStr = xStr & "   AND SVJ_受注予定照会.作成日時     = TBL_企業合計.作成日時"
			xStr = xStr & "   AND SVJ_受注予定照会.業者食材CD   = TBL_企業合計.業者食材CD"
			xStr = xStr & "   AND SVJ_受注予定照会.業者食材名称 = TBL_企業合計.業者食材名称"	
			xStr = xStr & "   AND SVJ_受注予定照会.規格         = TBL_企業合計.規格"	
			xStr = xStr & "   AND SVJ_受注予定照会.入数         = TBL_企業合計.入数"
			xStr = xStr & "   AND SVJ_受注予定照会.企業CD       = TBL_企業合計.企業CD"
			'==出力条件:納品日単位 出力順:納品日店舗==
			If asstrJoken = "2" And asstrSort = "1" Then
				xStr = xStr & "   AND SVJ_受注予定照会.納品日   = TBL_企業合計.納品日"
    	    End If
			xStr = xStr & "  LEFT JOIN("
     	    xStr = xStr & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xStr = xStr & "		       , MAX(納品日) AS 納品日TO"
     	    xStr = xStr & "		       , MAX(曜日) AS 曜日TO"
       	    xStr = xStr & "		       , SESSIONID"
     	    xStr = xStr & "		       , 作成日時"
 			xStr = xStr & "        FROM SVJ_受注予定照会"
 			xStr = xStr & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "         AND 作成日時  = '" & agstrDateTime & "'"
			xStr = xStr & "		  GROUP BY "
     		xStr = xStr & "		        SESSIONID"
     		xStr = xStr & "		      , 作成日時"
     		xStr = xStr & "		  )納品日抽出"
			xStr = xStr & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xStr = xStr & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
	
			'==出力条件:納品日単位 出力順:店舗納品日==
			If asstrJoken = "2" And asstrSort = "2" Then			
				xStr = xStr & "  LEFT JOIN "
  				xStr = xStr & "       (SELECT SESSIONID"
  				xStr = xStr & "             , 作成日時"
  				xStr = xStr & "             , 業者食材CD"
  				xStr = xStr & "             , 業者食材名称"
  				xStr = xStr & "             , 規格"
  				xStr = xStr & "             , 入数"
  				xStr = xStr & "             , 企業CD"
  				xStr = xStr & "             , 店舗CD"
  				xStr = xStr & "             , SUM(受注予定数量) AS 店舗合計"
  				xStr = xStr & "          FROM SVJ_受注予定照会"
  				xStr = xStr & "         WHERE SESSIONID = '" & agstrSessionID & "'"
				xStr = xStr & "           AND 作成日時  = '" & agstrDateTime & "'"
				xStr = xStr & "		    GROUP BY "
     			xStr = xStr & "               SESSIONID"
     			xStr = xStr & "             , 作成日時"
     			xStr = xStr & "             , 業者食材CD"
     			xStr = xStr & "             , 業者食材名称"
     			xStr = xStr & "             , 規格"
     			xStr = xStr & "             , 入数"
     			xStr = xStr & "             , 企業CD "
     			xStr = xStr & "             , 店舗CD "
 				xStr = xStr & "       ) TBL_店舗合計"
				xStr = xStr & "    ON SVJ_受注予定照会.SESSIONID    = TBL_店舗合計.SESSIONID"
				xStr = xStr & "   AND SVJ_受注予定照会.作成日時     = TBL_店舗合計.作成日時"
				xStr = xStr & "   AND SVJ_受注予定照会.業者食材CD   = TBL_店舗合計.業者食材CD"
				xStr = xStr & "   AND SVJ_受注予定照会.業者食材名称 = TBL_店舗合計.業者食材名称"	
				xStr = xStr & "   AND SVJ_受注予定照会.規格         = TBL_店舗合計.規格"	
				xStr = xStr & "   AND SVJ_受注予定照会.入数         = TBL_店舗合計.入数"
				xStr = xStr & "   AND SVJ_受注予定照会.企業CD       = TBL_店舗合計.企業CD"
				xStr = xStr & "   AND SVJ_受注予定照会.店舗CD       = TBL_店舗合計.店舗CD"
    	    End If
    	    
    	    xStr = xStr & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "'"
    	    
    	    '==出力条件:納品日集計==
    	    If asstrJoken = "1" Then
    			xStr = xStr & " GROUP BY "
        		xStr = xStr & "   SVJ_受注予定照会.業者食材CD"	
        		xStr = xStr & " , SVJ_受注予定照会.業者食材名称"
    			xStr = xStr & " , SVJ_受注予定照会.規格"
    			xStr = xStr & " , SVJ_受注予定照会.入数"
     			xStr = xStr & " , 発注単位"
    			xStr = xStr & " , SVJ_受注予定照会.企業CD"
    			xStr = xStr & " , 企業名称"
    			xStr = xStr & " , 店舗CD"
    			xStr = xStr & " , 店舗名称"
    			xStr = xStr & " , 企業合計"
    			xStr = xStr & " , TBL_総合計.総合計"
    			xStr = xStr & " , 納品日FROM "
    			xStr = xStr & " , 納品日TO " 
    			xStr = xStr & " ORDER BY "
        		xStr = xStr & "   SVJ_受注予定照会.業者食材CD"
        		xStr = xStr & " , SVJ_受注予定照会.企業CD"
    			xStr = xStr & " , SVJ_受注予定照会.店舗CD"
    	    End If
    	    
    	    '==出力条件:納品日単位 出力順:納品日店舗==
    	    If asstrJoken = "2" And asstrSort = "1" Then
    	        xStr = xStr & " GROUP BY "
    			xStr = xStr & "   SVJ_受注予定照会.納品日"
    			xStr = xStr & " , SVJ_受注予定照会.曜日"
    			xStr = xStr & " , SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & " , SVJ_受注予定照会.業者食材名称"
    			xStr = xStr & " , SVJ_受注予定照会.規格"
    			xStr = xStr & " , SVJ_受注予定照会.入数"
     			xStr = xStr & " , 発注単位"
    			xStr = xStr & " , SVJ_受注予定照会.企業CD"
    			xStr = xStr & " , 企業名称"
    			xStr = xStr & " , 店舗CD"
    			xStr = xStr & " , 店舗名称"
    			xStr = xStr & " , 企業合計"
    			xStr = xStr & " , TBL_総合計.総合計"
    			xStr = xStr & " , 納品日FROM "
    			xStr = xStr & " , 納品日TO "
    			xStr = xStr & " ORDER BY "
    			xStr = xStr & "   SVJ_受注予定照会.納品日"
    			xStr = xStr & " , SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & " , SVJ_受注予定照会.企業CD"
    			xStr = xStr & " , SVJ_受注予定照会.店舗CD"
        	End If
        	
    	    '==出力条件:納品日単位 出力順:店舗納品日==
    	    If asstrJoken = "2" And asstrSort = "2" Then
    	    	xStr = xStr & " ORDER BY "
    			xStr = xStr & "   SVJ_受注予定照会.業者食材CD"
    			xStr = xStr & " , SVJ_受注予定照会.企業CD"
    			xStr = xStr & " , SVJ_受注予定照会.店舗CD"
    			xStr = xStr & " , SVJ_受注予定照会.納品日"
    	    End If
        
        Case "2"	'店舗別
           	    		
    		'==出力条件:納品日集計==
    	    If asstrJoken = "1" Then
     			xStr = xStr & "SELECT '' AS 納品日"
     			xStr = xStr & "     , '' AS 曜日"
     		End If
     		
     		'==出力条件:納品日単位==
    	    If asstrJoken = "2" Then
     			xStr = xStr & "SELECT 納品日"
     			xStr = xStr & "     , 曜日"
     		End If
           	xStr = xStr & "     , SVJ_受注予定照会.業者食材CD"
           	xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
           	xStr = xStr & "     , SVJ_受注予定照会.規格"
           	xStr = xStr & "     , SVJ_受注予定照会.入数"
           	xStr = xStr & "     , SUM(受注予定数量)"
           	xStr = xStr & "     , SVJ_受注予定照会.発注単位"
           	xStr = xStr & "     , SVJ_受注予定照会.企業CD"
           	xStr = xStr & "     , SVJ_受注予定照会.企業名称"
           	xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
           	xStr = xStr & "     , SVJ_受注予定照会.店舗名称"
           	xStr = xStr & "     , (SVJ_受注予定照会.企業CD + SVJ_受注予定照会.店舗CD) AS 企業店舗CD"
           	xStr = xStr & "     , 納品日FROM"
    		xStr = xStr & "     , 納品日TO"
			
			'==出力条件:納品日単位 出力順:店舗食材納品日==
			If asstrJoken = "2" And asstrSort  = "3" Then
    			xStr = xStr & " , 店舗合計"
    		End If
    		
    	    xStr = xStr & "  FROM SVJ_受注予定照会"
    	    xStr = xStr & "  LEFT JOIN("
     	    xStr = xStr & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xStr = xStr & "		       , MAX(納品日) AS 納品日TO"
     	    xStr = xStr & "		       , MAX(曜日) AS 曜日TO"
       	    xStr = xStr & "		       , SESSIONID"
     	    xStr = xStr & "		       , 作成日時"
 			xStr = xStr & "        FROM SVJ_受注予定照会"
 			xStr = xStr & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "         AND 作成日時  = '" & agstrDateTime & "'"
			xStr = xStr & "		  GROUP BY "
     		xStr = xStr & "		        SESSIONID"
     		xStr = xStr & "		      , 作成日時"
     		xStr = xStr & "		  )納品日抽出"
			xStr = xStr & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xStr = xStr & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
			
			'==出力条件:納品日単位 出力順:店舗食材納品日==
			If asstrJoken = "2" And asstrSort  = "3" Then
				xStr = xStr & "  LEFT JOIN "
  				xStr = xStr & "       (SELECT SESSIONID"
  				xStr = xStr & "             , 作成日時"
  				xStr = xStr & "             , 業者食材CD"
  				xStr = xStr & "             , 業者食材名称"
  				xStr = xStr & "             , 規格"
  				xStr = xStr & "             , 入数"
  				xStr = xStr & "             , 企業CD"
  				xStr = xStr & "             , 店舗CD"
  				xStr = xStr & "             , SUM(受注予定数量) AS 店舗合計"
  				xStr = xStr & "          FROM SVJ_受注予定照会"
  				xStr = xStr & "         WHERE SESSIONID = '" & agstrSessionID & "'"
				xStr = xStr & "           AND 作成日時  = '" & agstrDateTime & "'"
				xStr = xStr & "		    GROUP BY "
     			xStr = xStr & "               SESSIONID"
     			xStr = xStr & "             , 作成日時"
     			xStr = xStr & "             , 業者食材CD"
     			xStr = xStr & "             , 業者食材名称"
     			xStr = xStr & "             , 規格"
     			xStr = xStr & "             , 入数"
     			xStr = xStr & "             , 企業CD "
     			xStr = xStr & "             , 店舗CD "
 				xStr = xStr & "       ) TBL_店舗合計"
				xStr = xStr & "    ON SVJ_受注予定照会.SESSIONID    = TBL_店舗合計.SESSIONID"
				xStr = xStr & "   AND SVJ_受注予定照会.作成日時     = TBL_店舗合計.作成日時"
				xStr = xStr & "   AND SVJ_受注予定照会.業者食材CD   = TBL_店舗合計.業者食材CD"
				xStr = xStr & "   AND SVJ_受注予定照会.業者食材名称 = TBL_店舗合計.業者食材名称"	
				xStr = xStr & "   AND SVJ_受注予定照会.規格         = TBL_店舗合計.規格"	
				xStr = xStr & "   AND SVJ_受注予定照会.入数         = TBL_店舗合計.入数"
				xStr = xStr & "   AND SVJ_受注予定照会.企業CD       = TBL_店舗合計.企業CD"
				xStr = xStr & "   AND SVJ_受注予定照会.店舗CD       = TBL_店舗合計.店舗CD"				
			End If 
			
			xStr = xStr & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "' "
			xStr = xStr & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "' "
			
			'==出力条件:納品日集計==
			If asstrJoken = "1" Then 
				xStr = xStr & " GROUP BY"
				xStr = xStr & "       SVJ_受注予定照会.業者食材CD"
           		xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
           		xStr = xStr & "     , SVJ_受注予定照会.規格"
           		xStr = xStr & "     , SVJ_受注予定照会.入数"
           		xStr = xStr & "     , SVJ_受注予定照会.発注単位"
           		xStr = xStr & "     , SVJ_受注予定照会.企業CD"
           		xStr = xStr & "     , SVJ_受注予定照会.企業名称"
           		xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
           		xStr = xStr & "     , SVJ_受注予定照会.店舗名称"
           		xStr = xStr & "     , 納品日FROM "
    			xStr = xStr & "     , 納品日TO "
    			xStr = xStr & " ORDER BY"
    			xStr = xStr & "       企業CD"
    			xStr = xStr & "     , 店舗CD"
    			xStr = xStr & "     , 業者食材CD "
    		End If
    		
    		'==出力条件:納品日単位 出力順:納品日店舗==
    	    If asstrJoken = "2" Then
    			xStr = xStr & " GROUP BY"
				xStr = xStr & "       SVJ_受注予定照会.納品日"
           		xStr = xStr & "     , SVJ_受注予定照会.曜日"   			
				xStr = xStr & "     , SVJ_受注予定照会.業者食材CD"
           		xStr = xStr & "     , SVJ_受注予定照会.業者食材名称"
           		xStr = xStr & "     , SVJ_受注予定照会.規格"
           		xStr = xStr & "     , SVJ_受注予定照会.入数"
           		xStr = xStr & "     , SVJ_受注予定照会.発注単位"
           		xStr = xStr & "     , SVJ_受注予定照会.企業CD"
           		xStr = xStr & "     , SVJ_受注予定照会.企業名称"
           		xStr = xStr & "     , SVJ_受注予定照会.店舗CD"
           		xStr = xStr & "     , SVJ_受注予定照会.店舗名称"
           		xStr = xStr & "     , 納品日FROM "
    			xStr = xStr & "     , 納品日TO "
    			
    			'==出力順:店舗食材納品日==
    			If asstrSort = "3" Then
    				xStr = xStr & " , 店舗合計"
    			End If
    			
    			Select Case asstrSort
    			Case "1" '==出力順:納品日店舗==
    				xStr = xStr & " ORDER BY"
					xStr = xStr & "       納品日"    			
    				xStr = xStr & "     , 企業CD"
    				xStr = xStr & "     , 店舗CD"
    				xStr = xStr & "     , 業者食材CD "
    			Case "2" '==出力順:店舗納品日==
    				xStr = xStr & " ORDER BY"
    				xStr = xStr & "       企業CD"
    				xStr = xStr & "     , 店舗CD"
    				xStr = xStr & "     , 納品日"		
    				xStr = xStr & "     , 業者食材CD "
    			Case "3" '==出力順:店舗食材納品日==
    				xStr = xStr & " ORDER BY"
    				xStr = xStr & "       企業CD"
    				xStr = xStr & "     , 店舗CD"
    				xStr = xStr & "     , 業者食材CD "
    				xStr = xStr & "     , 納品日"	
    			End Select
    		End If
    		     	
     	Case "3"	'食材単位
     	
     		'==出力条件:納品日集計==
     		If asstrJoken = "1" Then 
     			xStr = xStr & "SELECT '' AS 納品日"
     			xStr = xStr & "     , '' AS 曜日"
     		else
     		'==出力条件:納品日単位==
     			xStr = xStr & "SELECT 納品日"
     			xStr = xStr & "     , 曜日"
       		End If
     	    xStr = xStr & "     , 業者食材CD"
     	    xStr = xStr & "     , 業者食材名称"
     	    xStr = xStr & "     , 規格"
     	    xStr = xStr & "     , 入数"
     	    xStr = xStr & "     , SUM(受注予定数量) AS 受注予定数量"
     	    xStr = xStr & "     , 発注単位"
     	    xStr = xStr & "     , 納品日FROM"
     		xStr = xStr & "     , 納品日TO"
			xStr = xStr & "  FROM SVJ_受注予定照会"
			xStr = xStr & "  LEFT JOIN("
     	    xStr = xStr & "		  SELECT MIN(納品日) AS 納品日FROM"
     	    xStr = xStr & "		       , MAX(納品日) AS 納品日TO"
     	    xStr = xStr & "		       , MAX(曜日) AS 曜日TO"
       	    xStr = xStr & "		       , SESSIONID"
     	    xStr = xStr & "		       , 作成日時"
 			xStr = xStr & "        FROM SVJ_受注予定照会"
 			xStr = xStr & "       WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "         AND 作成日時  = '" & agstrDateTime & "'"
			xStr = xStr & "		  GROUP BY "
     		xStr = xStr & "		        SESSIONID"
     		xStr = xStr & "		      , 作成日時"
     		xStr = xStr & "		  )納品日抽出"
			xStr = xStr & "	   ON SVJ_受注予定照会.SESSIONID = 納品日抽出.SESSIONID"
			xStr = xStr & "	  AND SVJ_受注予定照会.作成日時 = 納品日抽出.作成日時"
     	    xStr = xStr & " WHERE SVJ_受注予定照会.SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "   AND SVJ_受注予定照会.作成日時  = '" & agstrDateTime & "'"

     		'==出力条件:納品日集計==
     		If asstrJoken = "1" Then
     			xStr = xStr & " GROUP BY" 
     			xStr = xStr & "   納品日抽出.納品日FROM"
     			xStr = xStr & " , 納品日抽出.曜日TO"
     			xStr = xStr & " , 業者食材CD"
     			xStr = xStr & " , 業者食材名称"
     			xStr = xStr & " , 規格"
     			xStr = xStr & " , 入数"
     			xStr = xStr & " , 発注単位"
     			xStr = xStr & " , 納品日FROM"
     			xStr = xStr & " , 納品日TO"
     			xStr = xStr & " ORDER BY "
     			xStr = xStr & "	  業者食材CD "
       		else
     		'==出力条件:納品日単位==
     			xStr = xStr & " GROUP BY"
     			xStr = xStr & "   納品日"
     			xStr = xStr & " , 曜日"
     			xStr = xStr & " , 業者食材CD"
     			xStr = xStr & " , 業者食材名称"
     			xStr = xStr & " , 規格"
     			xStr = xStr & " , 入数"
     			xStr = xStr & " , 発注単位"
     			xStr = xStr & " , 納品日FROM"
     			xStr = xStr & " , 納品日TO"
     			xStr = xStr & " ORDER BY "
     			xStr = xStr & "   納品日"
     			xStr = xStr & " , 業者食材CD"
       		End If		
       		
    End Select 
		
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	Select Case agblnResultFlg
		Case SQL_NG
			Call asDisplayMsg(999)
			Call csOutputLogTxt(err.number, "afGetData(meisai_syokuzai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDisplayMsg(0)
			Exit Function
	End Select
	
	Dim xIdx        'ｲﾝﾃﾞｯｸｽ
	Dim titleKey    'ﾀｲﾄﾙｷｰ
	Dim nohinbiKey  '納品日ｷｰ
	Dim tenpoKey    '店舗ｷｰ
	Dim tenpoKei    '店舗計
	Dim tenpoCnt    '店舗数
	Dim nohinbiCnt  '納品日数
	Dim xFrom		'同一ｷｰｲﾝﾃﾞｯｸｽ
	Dim yFrom       '同一ｷｰｲﾝﾃﾞｯｸｽ
	
	'食材別でかつ(出力条件=納品日集計または(出力条件=納品日単位かつ出力順=納品日店舗))のとき、ｾﾙの結合数を取得
	If asstrRadData = "1" AND (asstrJoken = "1" OR (asstrJoken = "2" AND asstrSort = "1")) Then 
	
		'ｷｰ/店舗数/ｲﾝﾃﾞｯｸｽを初期化
		titleKey = agstrTblData(COL_SYOKUZAICD,0) & agstrTblData(COL_KIGYOUCD,0)
		nohinbiKey = agstrTblData(COL_NOUHINBI,0)
		tenpoCnt = 0
		xFrom = 0
	
		For xIdx = 0 To Ubound(agstrTblData,2)
			
			'納品日ｷｰが同じ場合
			If CStr(nohinbiKey) = CStr(agstrTblData(COL_NOUHINBI,xIdx)) Then
				
				If CStr(titleKey) = CStr(agstrTblData(COL_SYOKUZAICD,xIdx)) & CStr(agstrTblData(COL_KIGYOUCD,xIdx)) Then
					'ﾀｲﾄﾙｷｰが同じ場合店舗数をｶｳﾝﾄ
					tenpoCnt = tenpoCnt + 1
					If xIdx = Ubound(agstrTblData,2) Then
						agstrTblData(COL_TENPOSU,xFrom) = tenpoCnt
					End If
				Else
					'ﾀｲﾄﾙｷｰが異なるとき、店舗数をｾｯﾄ及び初期化
					agstrTblData(COL_TENPOSU,xFrom) = tenpoCnt
					xFrom = xIdx
					tenpoCnt = 1
					titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_KIGYOUCD,xIdx)
				End If
				
				'最終行の場合ｾｯﾄ
				If xIdx = Ubound(agstrTblData,2) Then
					agstrTblData(COL_TENPOSU,xFrom) = tenpoCnt
				End If
			
			Else
				'納品日ｷｰが異なるとき、店舗数をｾｯﾄ及び初期化
				agstrTblData(COL_TENPOSU,xFrom) = tenpoCnt
				xFrom = xIdx
				tenpoCnt = 1
				titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_KIGYOUCD,xIdx)
				nohinbiKey = agstrTblData(COL_NOUHINBI,xIdx)
				
				'最終行の場合ｾｯﾄ
				If xIdx = Ubound(agstrTblData,2) Then
					agstrTblData(COL_TENPOSU,xFrom) = 1
				End If
			End If	
		Next

	End If
	
	'食材別でかつ(出力条件:納品日単位 出力順:店舗納品日)のとき、ｾﾙの結合数を取得
	If asstrRadData = "1" AND (asstrJoken = "2" AND asstrSort = "2") Then 
	
		'ﾀｲﾄﾙｷｰ/店舗ｷｰ/店舗数/納品日数/ｲﾝﾃﾞｯｸｽを初期化
		titleKey = agstrTblData(COL_SYOKUZAICD,0) & agstrTblData(COL_KIGYOUCD,0)
		tenpoKey = agstrTblData(COL_TENPOCD,0)
		tenpoKei = 0    '店舗毎の行数を保持(最終的には企業の行数を求める)
		nohinbiCnt = 0  '店舗毎の納品日数をｶｳﾝﾄ
		xFrom = 0       'ﾀｲﾄﾙｷｰがﾌﾞﾚｲｸしたときのindex
		yFrom = 0       '店舗ｷｰがﾌﾞﾚｲｸしたときのindex
	
		For xIdx = 0 To Ubound(agstrTblData,2)
			
			'ﾀｲﾄﾙｷｰが同じ場合
			If CStr(titleKey) = CStr(agstrTblData(COL_SYOKUZAICD,xIdx)) & CStr(agstrTblData(COL_KIGYOUCD,xIdx)) Then
				
				If CStr(tenpoKey) = CStr(agstrTblData(COL_TENPOCD,xIdx)) Then
					'店舗ｷｰが同じ場合、納品日数をｶｳﾝﾄ
					nohinbiCnt = nohinbiCnt + 1
				Else
					'店舗ｷｰが異なるとき、店舗納品日数に納品日数 + 1(店舗の数)を追加・店舗計をｾｯﾄ・初期化
					agstrTblData(COL_TENPONOHINBISU,yFrom) = nohinbiCnt + 1
					tenpoKei = tenpoKei + (nohinbiCnt + 1 )
					yFrom = xIdx
					nohinbiCnt = 1
					tenpoKey = agstrTblData(COL_TENPOCD,xIdx)
				End If
				
				'最終行の場合ｾｯﾄ
				If xIdx = Ubound(agstrTblData,2) Then
					agstrTblData(COL_TENPONOHINBIKEI,xFrom) = tenpoKei + nohinbiCnt + 1
					agstrTblData(COL_TENPONOHINBISU,yFrom) = nohinbiCnt + 1
				End If
				
			Else
				'ﾀｲﾄﾙｷｰが異なるとき、店舗数をｾｯﾄ及び初期化
				agstrTblData(COL_TENPONOHINBIKEI,xFrom) = tenpoKei + (nohinbiCnt + 1 ) 
				agstrTblData(COL_TENPONOHINBISU,yFrom) = nohinbiCnt + 1
				xFrom = xIdx
				yFrom = xIdx
				tenpoKei = 0
				nohinbiCnt = 1
				titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_KIGYOUCD,xIdx)
				tenpoKey = agstrTblData(COL_TENPOCD,xIdx)
				
				'最終行の場合ｾｯﾄ
				If xIdx = Ubound(agstrTblData,2) Then
					agstrTblData(COL_TENPONOHINBIKEI,xIdx) = 2
					agstrTblData(COL_TENPONOHINBISU,xIdx) = 2
				End If
								
			End If	
		Next

	End If
		
	afGetData = True

End Function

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
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(meisai_syokuzai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asDisplayMsg(999)
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
Dim acintNumIn
Dim apintNum
Dim apintKekka
Dim apintLen
   
    if xNum <> "" then
		acintNumIn = Split(xNum,".")
		apintNum = acintNumIn(0)
		select case len(apintNum)
		case 1,2,3
			apintKekka = apintNum
		case 6,5,4
			apintLen = len(apintNum) - 3
			apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)				
		case 7,8,9
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	
		end select
	
		if ubound(acintNumIn,1)>0 then
		apintKekka = apintKekka & "." & acintNumIn(1)
		end if
	end if
	cfKanmaformat = apintKekka

end function
%>

<%

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする           by 北原
'*            : 2010/06/07 Rev 10.6.7 検索条件の追加による修正  by 西野
'*            : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim titleKey        'ﾀｲﾄﾙｷｰ項目
Dim kigyouKey       '企業ｷｰ項目
Dim kigyoutenpoKey	'企業店舗ｷｰ項目
Dim nohinbiKey      '納品日ｷｰ項目
Dim syokuzaiKey     '食材ｷｰ項目
Dim xNouhinbiFrom   'index
Dim xNouhinbiTo     'index
	
	titleKey = ""
	kigyouKey = ""
	
	'改ページボタン表示判別
	Select Case agblnResultFlg
	Case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	Case BUTTON_NEXT
	'次へボタン
	xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	Case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	Case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	End Select
	
	Select Case asstrRadData
	Case "1"	'食材別
		xNouhinbiFrom    = 14 '納品日FROM
		xNouhinbiTo      = 15 '納品日TO
	Case "2"	'店舗別
		xNouhinbiFrom    = 13 '納品日FROM
		xNouhinbiTo      = 14 '納品日TO
	Case "3"	'食材単位
		xNouhinbiFrom    = 8  '納品日FROM
		xNouhinbiTo      = 9  '納品日TO
	End Select
	
'HTML作成
%>

<BODY onload="frmMeisai.hidOldKensu.value=frmMeisai.selPage.value;">
    <CENTER>
	<FORM action="meisai_syokuzai.asp" method="post" name="frmMeisai" target="_self" onsubmit="return false" scrolling="yes"> 
	
	<TABLE align="center" width="800px">
	<TR height="20px">
		<TD nowrap align ="left" valign ="bottom"><FONT color="red"><STRONG>	
		<% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(xNouhinbiFrom,0),1,4)%>年<%=Mid(agstrTblData(xNouhinbiFrom,0),6,2)%>月<%=Mid(agstrTblData(xNouhinbiFrom,0),9,2)%>日<% = "(" & WeekdayName(Weekday(agstrTblData(xNouhinbiFrom,0)),1) & ")"%>～
				<%=Mid(agstrTblData(xNouhinbiTo,0),1,4)%>年<%=Mid(agstrTblData(xNouhinbiTo,0),6,2)%>月<%=Mid(agstrTblData(xNouhinbiTo,0),9,2)%>日<% = "(" & WeekdayName(Weekday(agstrTblData(xNouhinbiTo,0)),1) & ")"%>
		</STRONG></FONT></TD>
		<TD nowrap align ="right" ><INPUT type="button" value="閉じる" name="btnClose" style="WIDTH:75px;HEIGHT:20px;" onclick="parent.close();"></TD>
	</TR>
	<TR height="42px">
		<TD nowrap></TD>
		<TD nowrap><FONT color="red">注）締時間前の未確定データが表示されます。締時間後の確定データは受注確定照会等でご確認ください。</BR>
			締時間付近での検索時は、画面を切り替えると件数や金額が変わる場合がございますのでご注意ください。</FONT></TD>
	</TR>
	</TABLE>
	<TABLE align="center">
	<TR height="21px">
		<TD nowrap align="right" width="80px"><%=xButtonBack%></TD>
		<TD nowrap width="260px">
		<TABLE width="100%" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<TR height="21px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap align="center" width="100%" border="1">
			<FONT color="white">件数：
			<STRONG><% = aglngTotalData %></STRONG>
			件（</FONT>
			<select name="selPage" style="width: 45px" onchange="MovePage(this.value,<%=ubound(agstrTblData,2)+1%>);">
			<%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
				if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
					%><OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION><%
				else
					%><OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
				end if
			next%></select>
			<FONT color="white">/ <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）</FONT>
			</TD></TR></TABLE></TD>
			<INPUT type="hidden" name="hidOldKensu">
		<TD nowrap align="left" width="80px"><%=xButtonNext%></TD>
	</TR>
	</TABLE>
	
	<DIV id="Layer_Bottom" style="overflow-y: scroll; height:550px; overflow-y:auto;">
	<TABLE width="900px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">

<%If asstrRadData = "1" Then '食材単位%>
	<!--【ﾃｰﾌﾞﾙ分割】-->
	<COLGROUP width="100px"></COLGROUP>
	<COLGROUP width="250px"></COLGROUP>
	<COLGROUP width="100px"></COLGROUP>
	<COLGROUP width="110px"></COLGROUP>
	<COLGROUP width="70px"></COLGROUP>
	<COLGROUP width="70px"></COLGROUP>
	<COLGROUP width="80px"></COLGROUP>
	<COLGROUP width="120px"></COLGROUP>
	
	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR height="25px" bgcolor="#669966">
		<TD nowrap align="center"><FONT color="white">食材コード</FONT></TD>
		<TD nowrap align="center"><FONT color="white">食材名称</FONT></TD>
		<TD nowrap align="center" colspan="2"><FONT color="white">規格</FONT></TD>
		<TD nowrap align="center"><FONT color="white">入数</FONT></TD>
		<TD nowrap align="center"><FONT color="white">単位</FONT></TD>
		<TD nowrap align="center" colspan="2" rowspan="2"><FONT color="white">受注予定数量</FONT></TD>
	</TR>
	<TR height="25px" bgcolor="#669966">
		<TD nowrap align="center"><FONT color="white">企業コード</FONT></TD>
		<TD nowrap align="center"><FONT color="white">企業名称</FONT></TD>
		<TD nowrap align="center"><FONT color="white">店舗コード</FONT></TD>
		<TD nowrap align="center" colspan="3"><FONT color="white">店舗名称</FONT></TD>
	</TR>
	
	<%For xIdx = 0 To Ubound(agstrTblData,2)%>
		
		<%'出力条件:納品日単位かつ出力順:納品日店舗%>
		<%If asstrJoken = "2" AND asstrSort = "1" Then %>
			
			<%If CStr(agstrTblData(COL_NOUHINBI,xIdx)) <> CStr(nohinbiKey) Then%>
			<!--【ﾗﾍﾞﾙ】納品日-->
				<TR height="25px" bgcolor="Coral">		
					<TD nowrap align="left" colspan="8"><% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),1,4)%>年<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),6,2)%>月<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),9,2)%>日<%=agstrTblData(COL_YOUBI,xIdx)%></TD>
				</TR>
				<% nohinbiKey = agstrTblData(COL_NOUHINBI,xIdx) %>
				<% titleKey = "" %>
				<% kigyouKey = "" %>
				<% kigyoutenpoKey = "" %>
			<%End If%>
		<%End If%>
		
		<!--【ﾗﾍﾞﾙ】食材情報-->
		<%If CStr(agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_SYOKUZAINM,xIdx) & agstrTblData(COL_KIKAKU,xIdx) & agstrTblData(COL_IRISUU,xIdx)) <> CStr(titleKey) Then%>
		<TR height="25px" bgcolor="peachpuff">
			<TD nowrap align="right"><%=cfSetSpace(agstrTblData(COL_SYOKUZAICD,xIdx))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_SYOKUZAINM,xIdx))%></TD>
			<TD nowrap align="left" colspan="2"><%=cfSetSpace(agstrTblData(COL_KIKAKU,xIdx))%></TD>
			<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_IRISUU,xIdx)))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_TANI,xIdx))%></TD>
			<TD nowrap align="right" colspan="2"><%=cfKanmaformat(agstrTblData(COL_SOUGOUKEI,xIdx))%></TD>
		</TR>
		<% titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_SYOKUZAINM,xIdx) & agstrTblData(COL_KIKAKU,xIdx) & agstrTblData(COL_IRISUU,xIdx) %>
		<% kigyouKey = "" %>
		<% kigyoutenpoKey = "" %>
		<%End If%>
		
		<%'出力条件:納品日集計 または 出力条件:納品日単位かつ出力順:納品日店舗%>
		<%If asstrJoken = "1" OR (asstrJoken = "2" AND asstrSort = "1") Then %>
		<!--【ﾗﾍﾞﾙ】企業・店舗情報-->
		<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx)) <> CStr(kigyouKey) Then%>
			<TD nowrap align="right" rowspan="<%=agstrTblData(COL_TENPOSU,xIdx)%>"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
			<TD nowrap align="left" rowspan="<%=agstrTblData(COL_TENPOSU,xIdx)%>"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
			<%End If%>
			<TD nowrap align="right"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
			<TD nowrap align="left" colspan="3"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
			<TD nowrap align="right" ><%=agstrTblData(COL_YOTEISURYOU,xIdx)%></TD>
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx)) <> CStr(kigyouKey) Then%>
			<TD nowrap align="right" valign="top" rowspan="<%=agstrTblData(COL_TENPOSU,xIdx)%>"><%=cfKanmaformat(agstrTblData(COL_KIGYOUKEI,xIdx))%></TD>
			<% kigyouKey = agstrTblData(COL_KIGYOUCD,xIdx) %>
			<%End If%>
		</TR>
		<%End If%>
		
		<%'出力条件:納品日単位かつ出力順:店舗納品日%>
		<%If asstrJoken = "2" AND asstrSort = "2" Then%>
		<!--【ﾗﾍﾞﾙ】企業・店舗情報-->
		<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx)) <> CStr(kigyouKey) Then%>
			<TD nowrap align="right" rowspan="<%=agstrTblData(COL_TENPONOHINBIKEI,xIdx)%>"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
			<TD nowrap align="left" rowspan="<%=agstrTblData(COL_TENPONOHINBIKEI,xIdx)%>"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
			<%End If%>
			
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx) & agstrTblData(COL_TENPOCD,xIdx)) <> CStr(kigyoutenpoKey) Then%>		
			<TD nowrap align="right" valign="top" rowspan="<%=agstrTblData(COL_TENPONOHINBISU,xIdx)%>"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
			<TD nowrap align="left" colspan="3"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
			<TD nowrap align="right" ><%=agstrTblData(COL_TENPOKEI,xIdx)%></TD>
			<%Else%>
			<TD nowrap align="left" colspan="3"  bgcolor="Coral"><% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),1,4)%>年<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),6,2)%>月<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),9,2)%>日<%=agstrTblData(COL_YOUBI,xIdx)%></TD>
			<TD nowrap align="right" bgcolor="Coral"><%=agstrTblData(COL_YOTEISURYOU,xIdx)%></TD>
			<%End If%>
			
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx)) <> CStr(kigyouKey) Then%>
			<TD nowrap align="right" valign="top" rowspan="<%=agstrTblData(COL_TENPONOHINBIKEI,xIdx)%>"><%=cfKanmaformat(agstrTblData(COL_KIGYOUKEI,xIdx))%></TD>
			<% kigyouKey = agstrTblData(COL_KIGYOUCD,xIdx) %>
			<%End If%>
			
			<%'kigyoutenpoKeyがﾌﾞﾚｲｸした場合、納品日ﾃﾞｰﾀが記載されていないので、もう一度ﾙｰﾌﾟ処理をまわす%>
			<%If CStr(agstrTblData(COL_KIGYOUCD,xIdx) & agstrTblData(COL_TENPOCD,xIdx)) <> CStr(kigyoutenpoKey) Then%>	
			<% kigyoutenpoKey = agstrTblData(COL_KIGYOUCD,xIdx) & agstrTblData(COL_TENPOCD,xIdx) %>
			<% xIdx = xIdx - 1 %>
			<%End If%>
		</TR>
		<%End If%>
	
	<%Next%>

<%ElseIf asstrRadData = "2" Then '店舗単位%>
	
	<!--【ﾃｰﾌﾞﾙ分割】-->
	<COLGROUP width="100px"></COLGROUP>
	<COLGROUP width="300px"></COLGROUP>
	<COLGROUP width="100px"></COLGROUP>
	<COLGROUP width="60px"></COLGROUP>
	<COLGROUP width="70px"></COLGROUP>
	<COLGROUP width="100px"></COLGROUP>
	<COLGROUP width="70px"></COLGROUP>
	
	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR height="25px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap align="center"><FONT color="white">企業コード</FONT></TD>
		<TD nowrap align="center"><FONT color="white">企業名称</FONT></TD>
		<TD nowrap align="center"><FONT color="white">店舗コード</FONT></TD>
		<TD nowrap align="center" colspan="4"><FONT color="white">店舗名称</FONT></TD>
	</TR>
		
	<TR height="25px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap align="center"><FONT color="white">食材コード</FONT></TD>
		<TD nowrap align="center"><FONT color="white">食材名称</FONT></TD>
		<TD nowrap align="center" colspan="2"><FONT color="white">規格</FONT></TD>
		<TD nowrap align="center"><FONT color="white">入数</FONT></TD>
		<TD nowrap align="center"><FONT color="white">受注予定数量</FONT></TD>
		<TD nowrap align="center"><FONT color="white">単位</FONT></TD>
	</TR>

	<%For xIdx = 0 To Ubound(agstrTblData,2)%>
	
		<%'出力条件:納品日集計 または 出力条件:納品日単位 出力順:店舗食材納品日%>
		<%If asstrJoken = "1" Or (asstrJoken = "2" And asstrSort = "3" ) Then%>
			<%If CStr(agstrTblData(COL_KIGYOUTENPO,xIdx)) <> CStr(titleKey) Then%>
			<!--【ﾗﾍﾞﾙ】企業・店舗情報-->
				<TR height="25px" bgcolor="peachpuff">		
					<TD nowrap align="right"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
					<TD nowrap align="left"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
					<TD nowrap align="right"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
					<TD nowrap align="left" colspan="4"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
				</TR>
				<% titleKey = agstrTblData(COL_KIGYOUTENPO,xIdx) %>
				<% syokuzaiKey = "" %>
			<%End If%>
		<%End If%>
		
		<%'出力条件:納品日単位かつ出力順:納品日店舗%>
		<%If asstrJoken = "2" AND asstrSort = "1" Then%>

			<%If CStr(agstrTblData(COL_NOUHINBI,xIdx)) <> CStr(nohinbiKey) Then%>
			<!--【ﾗﾍﾞﾙ】納品日-->
				<TR height="25px" bgcolor="Coral">		
					<TD nowrap align="left" colspan="8"><% = apstrLblNouhinbiDate %>：<%=agstrTblData(COL_NOUHINBI,xIdx)%><%=agstrTblData(COL_YOUBI,xIdx)%></TD>
				</TR>
				<% nohinbiKey = agstrTblData(COL_NOUHINBI,xIdx) %>
				<% titleKey = "" %>
			<%End If%>

			<%If CStr(agstrTblData(COL_KIGYOUTENPO,xIdx)) <> CStr(titleKey) Then%>
			<!--【ﾗﾍﾞﾙ】企業・店舗情報-->
				<TR height="25px" bgcolor="peachpuff">		
					<TD nowrap align="right"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
					<TD nowrap align="left"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
					<TD nowrap align="right"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
					<TD nowrap align="left" colspan="4"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
				</TR>
				<% titleKey = agstrTblData(COL_KIGYOUTENPO,xIdx) %>
			<%End If%>
		<%End If%>
		
		<%'出力条件:納品日単位かつ出力順:店舗納品日%>
		<%If asstrJoken = "2" AND asstrSort = "2" Then%>

			<%If CStr(agstrTblData(COL_KIGYOUTENPO,xIdx)) <> CStr(titleKey) Then%>
			<!--【ﾗﾍﾞﾙ】企業・店舗情報-->
				<TR height="25px" bgcolor="peachpuff">		
					<TD nowrap align="right"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
					<TD nowrap align="left"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
					<TD nowrap align="right"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
					<TD nowrap align="left" colspan="4"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
				</TR>
				<% titleKey = agstrTblData(COL_KIGYOUTENPO,xIdx) %>
				<% nohinbiKey = "" %>
			<%End If%>
			
			<%If CStr(agstrTblData(COL_NOUHINBI,xIdx)) <> CStr(nohinbiKey) Then%>
			<!--【ﾗﾍﾞﾙ】納品日-->
				<TR height="25px" bgcolor="Coral">		
					<TD nowrap align="left" colspan="8"><% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),1,4)%>年<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),6,2)%>月<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),9,2)%>日<%=agstrTblData(COL_YOUBI,xIdx)%></TD>
				</TR>
				<% nohinbiKey = agstrTblData(COL_NOUHINBI,xIdx) %>
			<%End If%>

		<%End If%>
		
		<%'出力条件:納品日単位かつ出力順:店舗食材納品日%>
		<%If asstrJoken = "2" AND asstrSort = "3" Then %>
		
			<!--【ﾗﾍﾞﾙ】食材情報-->
			<%If CStr(agstrTblData(COL_SYOKUZAICD,xIdx)) <> CStr(syokuzaiKey) Then%>
			<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">	
				<TD nowrap align="right"><%=cfSetSpace(agstrTblData(COL_SYOKUZAICD,xIdx))%></TD>
				<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_SYOKUZAINM,xIdx))%></TD>
				<TD nowrap align="left" colspan="2"><%=cfSetSpace(agstrTblData(COL_KIKAKU,xIdx))%></TD>
				<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_IRISUU,xIdx)))%></TD>
				<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_NOHINBIKEI,xIdx)))%></TD>
				<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_TANI,xIdx))%></TD>
			</TR>
			<% syokuzaiKey = agstrTblData(COL_SYOKUZAICD,xIdx) %>
			<%End If%>
			
			<!--【ﾗﾍﾞﾙ】納品日-->
			<TR height="25px" bgcolor="Coral">		
				<TD nowrap align="right" colspan="5"><% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),1,4)%>年<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),6,2)%>月<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),9,2)%>日<%=agstrTblData(COL_YOUBI,xIdx)%></TD>
				<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_YOTEISURYOU,xIdx)))%></TD>
				<TD nowrap align="left"></TD>
			</TR>
		
		<%Else%>
			
		<!--【ﾗﾍﾞﾙ】食材情報-->
		<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">	
			<TD nowrap align="right"><%=cfSetSpace(agstrTblData(COL_SYOKUZAICD,xIdx))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_SYOKUZAINM,xIdx))%></TD>
			<TD nowrap align="left" colspan="2"><%=cfSetSpace(agstrTblData(COL_KIKAKU,xIdx))%></TD>
			<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_IRISUU,xIdx)))%></TD>
			<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_YOTEISURYOU,xIdx)))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_TANI,xIdx))%></TD>
		</TR>

		<%End If%>
	
	<%Next%>

<%Elseif asstrRadData = "3" Then '食材単位%>
	
	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR height="25px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap width="100px" align="center"><FONT color="white">食材コード</FONT></TD>
		<TD nowrap width="300px" align="center"><FONT color="white">食材名称</FONT></TD>
		<TD nowrap width="160px" align="center"><FONT color="white">規格</FONT></TD>
		<TD nowrap width="70px" align="center"><FONT color="white">入数</FONT></TD>
		<TD nowrap width="100px" align="center"><FONT color="white">受注予定数量</FONT></TD>
		<TD nowrap width="70px" align="center"><FONT color="white">単位</FONT></TD>
	</TR>
	
	<%For xIdx = 0 To Ubound(agstrTblData,2)%>
		
		<!--【ﾗﾍﾞﾙ】納品日-->
		<%If asstrJoken = "2" Then '出力条件:納品日単位%>
			<%If CStr(agstrTblData(COL_NOUHINBI,xIdx)) <> CStr(nohinbiKey) Then%>
				<TR height="25px" bgcolor="Coral">		
					<TD nowrap align="left" colspan="6"><% = apstrLblNouhinbiDate %>：<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),1,4)%>年<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),6,2)%>月<%=Mid(agstrTblData(COL_NOUHINBI,xIdx),9,2)%>日<%=agstrTblData(COL_YOUBI,xIdx)%></TD>
				</TR>
				<% nohinbiKey = agstrTblData(COL_NOUHINBI,xIdx) %>
			<%End If%>
		<%End If%>
		
		<!--【ﾗﾍﾞﾙ】食材情報-->		
		<TR height="25px" bgcolor="peachpuff">
			<TD nowrap align="right"><%=cfSetSpace(agstrTblData(COL_SYOKUZAICD,xIdx))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_SYOKUZAINM,xIdx))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_KIKAKU,xIdx))%></TD>
			<TD nowrap align="right"><%=cfSetSpace(cfKanmaformat(agstrTblData(COL_IRISUU,xIdx)))%></TD>
			<TD nowrap align="right"><%=cfKanmaformat(agstrTblData(COL_YOTEISURYOU,xIdx))%></TD>
			<TD nowrap align="left"><%=cfSetSpace(agstrTblData(COL_TANI,xIdx))%></TD>
		</TR>	
	<%Next%>

<%End If%>
		
	<!--【引継項目】ﾍﾟｰｼﾞ遷移-->
		<INPUT type="hidden" name="selKensuList" value="<%=apintHyojiKensu%>">			
		<INPUT type="hidden" name="hidKensakuHoukou">				
		<INPUT type="hidden" name="hidRcdNumber" value="<%=apintRcdNum%>">
		<INPUT type="hidden" name="hidDispKensu" value="<%=ubound(agstrTblData,2)+1%>">
		<INPUT type="hidden" name="hidTotalData" value="<%=clng(aglngTotalData)%>">
	<!--【引継項目】ﾒｲﾝ画面より-->	
		<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<INPUT type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
		<INPUT type="hidden" name="rdbJoken" value="<%=asstrJoken%>">
		<INPUT type="hidden" name="rdbDisp" value="<%=asstrRadData%>">
		<INPUT type="hidden" name="rdbSort" value="<%=asstrSort%>">
    </TR>
    </TABLE>
    </DIV>
	</FORM>
	</CENTER>
	</BODY>
	<script language="JavaScript">
	<!--

		parent.window.opener.parent.fraCommand.afDisOff();
        parent.window.opener.parent.fraKensakuJouken.afDisOff();
        
	//-->
	</script>
	</HTML>

<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
	Dim apstrMsg
	
	Select Case apintMsgCd
		Case 0
			apstrMsg = "検索データはありませんでした"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<SCRIPT language="javascript">
<!--
		parent.window.opener.parent.fraCommand.afDisOff();
        parent.window.opener.parent.fraKensakuJouken.afDisOff();

//-->
</SCRIPT>
	
<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD nowrap align="center">
			<CENTER>
			<FONT color="red"><STRONG><% = apstrMsg%></STRONG></FONT>
			</CENTER>
		</TD>
	</TR>
	</TABLE>
</BODY>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</HTML>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時
function MovePage(xNum)
{
var xNumber;
    frmMeisai.action='meisai_syokuzai.asp';
    frmMeisai.target='_self';
	xNumber=frmMeisai.hidRcdNumber.value;
	frmMeisai.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1,<%=ubound(agstrTblData,2)+1%>)==false){
		frmMeisai.selPage.value=frmMeisai.hidOldKensu.value;
		frmMeisai.hidRcdNumber.value=xNumber;
		return true;
	}
		parent.window.opener.parent.fraCommand.afDisOn();
        parent.window.opener.parent.fraKensakuJouken.afDisOn();
}

//ページボタン押下時の更新フラグのセット
function afNextUpdateMsg(jFlg,jCnt)
{
    frmMeisai.action='meisai_syokuzai.asp';
    frmMeisai.target='_self';
	frmMeisai.hidKensakuHoukou.value=jFlg;
	frmMeisai.submit();
	return;
}

//-->
</SCRIPT>

<%
end sub
%>