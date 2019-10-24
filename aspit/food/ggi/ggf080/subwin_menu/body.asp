<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	
	dim agstrMenuKbn		'検索条件・引数(ﾒﾆｭｰ・半製品区分)
	
'Add -S- Rev 13.7.9
	dim agstrTaisyoYM		'対象年月
'Add -E- Rev 13.7.9

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
	<body>
	</body>
	</html>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apintSyokuzai_From		'検索条件(ﾒﾆｭｰまたは食材CDFROM)
	dim apintSyokuzai_To		'検索条件(ﾒﾆｭｰまたは食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(ﾒﾆｭｰまたは食材名称)
	dim apstrTenpoCd			'検索条件・引数(店舗ｺｰﾄﾞ)
	dim apstrGyotaiCd			'検索条件・引数(業態ｺｰﾄﾞ)
	dim apstrMenuBmn			'検索条件・引数(ﾒﾆｭｰ部門ｺｰﾄﾞ)
	dim apstrHaikiDate			'検索条件・引数(廃棄日)

'Add -S- Rev 13.7.9
	Dim apstrBumonCd			'部門CD
	Dim apintKKSyokuzai			'経費科食材区分(0:含まない/1:含む)
'Add -E- Rev 13.7.9
	
	dim apstrSQL				'SQL文格納変数
	Dim xTenpoCd
	Dim xTenpoMenuFlg

'Add -S- Rev 13.7.9
	' 経費科目在庫計上区分
	If Request("rdoChkTanka") <> "" Then
		apintKKSyokuzai = Request("rdoChkTanka")
	Else
		apintKKSyokuzai = 1
	End If
'Add -E- Rev 13.7.9
	
	'検索食材CD
	apintSyokuzai_From = Request("txtFrom")
	apintSyokuzai_To = Request("txtTo")
	'検索食材名
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if

	'引継情報
	agstrMenuKbn = Request.QueryString("cgstrMenuKbn")
	apstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	apstrGyotaiCd = Request.QueryString("cgstrGyotaiCd")
	apstrHaikiDate = Request.QueryString("cgstrHaikiDate")
'Add -S- Rev 13.6.19
	'対象日の月度を求める
	if afGetHiduke(apstrHaikiDate) = false then exit sub
	'部門CD
	apstrBumonCd = Request.QueryString("cgstrBumonCd")
'Add -E- Rev 13.6.19

	'ﾒﾆｭｰ検索時はﾒﾆｭｰ部門CD
	if cint(agstrMenuKbn) = 0 then
		apstrMenuBmn = Request("SelMenuBmn")
	end if
	
	'メニューマスタ or 店舗メニューマスタ使用判断
	apstrSQL = ""
	apstrSQL = apstrSQL	& "SELECT 店舗CD"
	apstrSQL = apstrSQL	&  " FROM M_店舗ﾒﾆｭｰ"
	apstrSQL = apstrSQL	& " WHERE 企業CD = " & Session("wk_ComCD") 
	apstrSQL = apstrSQL	&	" AND 店舗CD = " & apstrTenpoCd

	xTenpoMenuFlg = cfGetSearchData(apstrSQL,xTenpoCd,true)
	select case xTenpoMenuFlg
		Case SQL_NG
			'--- ｴﾗｰ
			call csOutputLogTxt(err.number, "asEditTable(subwin_menu\body.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")
			call asErrorHTML	
			Exit sub
		Case SQL_SUCCESS
			xTenpoMenuFlg = 1
		Case Else
			xTenpoMenuFlg = 0
	end select

	'ﾒﾆｭｰ検索時
	if cint(agstrMenuKbn) = 0 then
		apstrSQL = " SELECT VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD,"
		apstrSQL = apstrSQL & " VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ名称,"
		apstrSQL = apstrSQL & " VM_店舗使用ﾒﾆｭｰ.売価, "
		apstrSQL = apstrSQL & " VM_店舗使用ﾒﾆｭｰ.原価,"
		apstrSQL = apstrSQL & " VM_店舗使用ﾒﾆｭｰ.新旧区分, "
		apstrSQL = apstrSQL & " VM_店舗使用ﾒﾆｭｰ.業店区分 "
'Add -S- Rev 13.7.9
		apstrSQL = apstrSQL & ", 0 AS 半製品区分"
		apstrSQL = apstrSQL & ", 0 AS ロス管理対象区分"
		apstrSQL = apstrSQL & ", 0 AS 配送部門CD"
		apstrSQL = apstrSQL & ", 0 AS 配送区分"
		apstrSQL = apstrSQL & ", 0 AS 店舗単価"
		apstrSQL = apstrSQL & ", '' AS 単位名称"
'Add -E- Rev 13.7.9
		apstrSQL = apstrSQL & " FROM VM_店舗使用ﾒﾆｭｰ"
		
		'M_ﾚｼﾋﾟjoin
		apstrSQL = apstrSQL & " LEFT JOIN "
		apstrSQL = apstrSQL & " (SELECT M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & "      FROM M_レシピ "
		if xTenpoMenuFlg = 1 then
			'M_店舗メニュー使用
			apstrSQL = apstrSQL & " WHERE M_レシピ.ﾚｼﾋﾟ区分 = 1"
		end if		
		apstrSQL = apstrSQL & "      GROUP BY M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD) as M_レシピ " 
		apstrSQL = apstrSQL & "   ON  VM_店舗使用ﾒﾆｭｰ.企業CD = M_レシピ.企業CD "
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.業態CD = M_レシピ.業態CD "
		apstrSQL = apstrSQL & "   AND CONVERT(varchar,VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_レシピ.ﾒﾆｭｰCD "
		
		'M_店舗ﾚｼﾋﾟjoin
		apstrSQL = apstrSQL & " LEFT JOIN "
		apstrSQL = apstrSQL & " (SELECT M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.店舗CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & "      FROM M_店舗ﾚｼﾋﾟ "
		apstrSQL = apstrSQL & "      GROUP BY M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.店舗CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD) as M_店舗ﾚｼﾋﾟ " 
		apstrSQL = apstrSQL & "   ON  VM_店舗使用ﾒﾆｭｰ.企業CD = M_店舗ﾚｼﾋﾟ.企業CD "
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
		apstrSQL = apstrSQL & "   AND CONVERT(varchar,VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "	
		
		'where 	
		apstrSQL = apstrSQL & " WHERE VM_店舗使用ﾒﾆｭｰ.企業CD=" & Session("wk_ComCD") 
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.店舗CD=" & apstrTenpoCd 
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.業態CD=" & apstrGyotaiCd
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= '" & apstrHaikiDate & "'"
		apstrSQL = apstrSQL & "   AND VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 >= '" & apstrHaikiDate & "'"
		if xTenpoMenuFlg = 0 then
			'M_メニュー使用
			apstrSQL = apstrSQL & " AND (M_ﾚｼﾋﾟ.企業CD is not null)"
		end if
	
		'どちらのﾚｼﾋﾟにも登録がないﾒﾆｭｰを除外
		apstrSQL = apstrSQL & "   AND not (M_ﾚｼﾋﾟ.企業CD is null and M_店舗ﾚｼﾋﾟ.企業CD is null)"
	    
	    '店舗ﾒﾆｭｰ部門に登録が有り
'	    if cint(request("hidGyoTenKbn")) = 1 then
'			apstrSQL = apstrSQL & " AND VM_店舗使用ﾒﾆｭｰ.業店区分=1 "
'	    end if
	    
		'ﾒﾆｭｰ部門CD
		if (apstrMenuBmn <> "NOSELECT") then
			apstrSQL = apstrSQL & " AND VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=" & apstrMenuBmn  
		end if
		'ﾒﾆｭｰCD FROM・TO
		if (apintSyokuzai_From <> "") then
			apstrSQL = apstrSQL & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & apintSyokuzai_From & "'"
		end if
		if (apintSyokuzai_To <> "") then
			apstrSQL = apstrSQL & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & apintSyokuzai_To & "'"
		end if
		'企業食材名称
		if apstrSyokuzai_Nm <> "" then
			apstrSQL = apstrSQL & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ名称 like '%" & apstrSyokuzai_Nm & "%'"
		end if
		'Order句
		apstrSQL = apstrSQL & " ORDER BY 1 "
	else
	
	'半製品検索時
		apstrSQL = "SELECT M_企業食材.企業食材CD, M_企業食材.企業食材名称, 0 as 売価, CASE WHEN ISNULL(WK.店舗単価, 0) = 0 THEN M_企業食材.半製品原価 ELSE WK.店舗単価 END "
		apstrSQL = apstrSQL & " ,0 as 新旧区分,1 as 業店区分 "
'Add -S- Rev 13.7.9
		apstrSQL = apstrSQL & ", M_企業食材.半製品区分"
		apstrSQL = apstrSQL & ", M_企業食材.ロス管理対象区分"
		apstrSQL = apstrSQL & ", M_企業食材.配送部門CD"
		apstrSQL = apstrSQL & ", M_企業食材.配送区分"
		apstrSQL = apstrSQL & ", ISNULL(WK.店舗単価, 0)"
		apstrSQL = apstrSQL & ", M_単位.単位名称 AS 単位名称"
'Add -E- Rev 13.7.9
		apstrSQL = apstrSQL & " FROM M_企業食材" 
		
		'M_ﾚｼﾋﾟjoin
		apstrSQL = apstrSQL & " LEFT JOIN "
		apstrSQL = apstrSQL & " (SELECT M_レシピ.企業CD,M_レシピ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & "      FROM M_レシピ "
		apstrSQL = apstrSQL & "      WHERE 企業CD=" & Session("wk_ComCD") 
		'apstrSQL = apstrSQL & "        AND 業態CD=" & apstrGyotaiCd
		apstrSQL = apstrSQL & "		   AND ﾒﾆｭｰ区分=1 " 
		apstrSQL = apstrSQL & "      GROUP BY M_レシピ.企業CD,M_レシピ.ﾒﾆｭｰCD) as M_レシピ " 
		apstrSQL = apstrSQL & "   ON  M_企業食材.企業CD = M_レシピ.企業CD "
		apstrSQL = apstrSQL & "   AND M_企業食材.企業食材CD = M_レシピ.ﾒﾆｭｰCD "		
		
		'M_店舗ﾚｼﾋﾟjoin
		apstrSQL = apstrSQL & " LEFT JOIN "
		apstrSQL = apstrSQL & " (SELECT M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & "      FROM M_店舗ﾚｼﾋﾟ "
		apstrSQL = apstrSQL & "      WHERE 企業CD=" & Session("wk_ComCD") 
		apstrSQL = apstrSQL & "        AND 店舗CD=" & apstrTenpoCd 		
		apstrSQL = apstrSQL & "		   AND ﾒﾆｭｰ区分=1 " 	
		apstrSQL = apstrSQL & "      GROUP BY M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD) as M_店舗ﾚｼﾋﾟ " 
		apstrSQL = apstrSQL & "   ON  M_企業食材.企業CD = M_店舗ﾚｼﾋﾟ.企業CD "
		apstrSQL = apstrSQL & "   AND M_企業食材.企業食材CD = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "	

'Add -S- Rev 13.7.9
		'M_単位join
		apstrSQL = apstrSQL & " LEFT JOIN "
		apstrSQL = apstrSQL & "   M_単位 "
		apstrSQL = apstrSQL & "   ON  M_企業食材.本部在庫単位 = M_単位.単位CD "

		If CInt(apintKKSyokuzai) = 0 Then
			'M_科目変換設定_優先順1join
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.店舗CD = " &	apstrTenpoCd
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.部門CD = " &	apstrBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
			apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
			'M_科目変換設定_優先順2join
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.店舗CD = " &	apstrTenpoCd
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.部門CD = " &	apstrBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
			'M_科目変換設定_優先順3join
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.部門CD = " &	apstrBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
			apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
			'M_科目変換設定_優先順4join
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.部門CD = " &	apstrBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
			'M_大分類join
			apstrSQL = apstrSQL & " LEFT JOIN "
			apstrSQL = apstrSQL & "   M_大分類 "
			apstrSQL = apstrSQL & "    ON M_企業食材.企業CD = M_大分類.企業CD "
			apstrSQL = apstrSQL & "   AND M_企業食材.大分類CD = M_大分類.大分類CD "
			'M_科目join
			apstrSQL = apstrSQL & " LEFT JOIN "
			apstrSQL = apstrSQL & "   M_科目 "
			apstrSQL = apstrSQL & "    ON M_大分類.企業CD = M_科目.企業CD "
			apstrSQL = apstrSQL & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
			apstrSQL = apstrSQL & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
			apstrSQL = apstrSQL & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
			apstrSQL = apstrSQL & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
			apstrSQL = apstrSQL & "   ,            ISNULL(M_大分類.科目CD, 0)"
			apstrSQL = apstrSQL & "              ) "
			apstrSQL = apstrSQL & "            ) "
			apstrSQL = apstrSQL & "          ) "
			apstrSQL = apstrSQL & "        ) = M_科目.科目CD "
		End If
		'G_在庫Fjoin
		apstrSQL = apstrSQL & " LEFT JOIN"
		apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & agstrTaisyoYM & "'<=年月 "
		apstrSQL = apstrSQL & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
		apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'<=年月 "
		apstrSQL = apstrSQL & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
		apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
		apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
		apstrSQL = apstrSQL & " ON (WK.企業CD = M_企業食材.企業CD"
		apstrSQL = apstrSQL & " AND WK.店舗CD = " & apstrTenpoCd
		apstrSQL = apstrSQL & " AND WK.企業食材CD = M_企業食材.企業食材CD) "
'Add -E- Rev 13.7.9
		
		apstrSQL = apstrSQL & " WHERE (M_企業食材.企業CD=" & Session("wk_ComCD") & ") "
		apstrSQL = apstrSQL & " AND (M_企業食材.半製品区分=1) " 
		
		'どちらのﾚｼﾋﾟにも登録がないﾒﾆｭｰを除外
		apstrSQL = apstrSQL & "   AND not (M_ﾚｼﾋﾟ.企業CD is null and M_店舗ﾚｼﾋﾟ.企業CD is null)"	

'Add -S- Rev 13.7.9
		If CInt(apintKKSyokuzai) = 0 Then
			apstrSQL = apstrSQL & " AND (M_科目.経費区分<>1) " 
		End If
'Add -E- Rev 13.7.9
			
		'ﾒﾆｭｰCD FROM・TO
		if (apintSyokuzai_From <> "") then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材CD >= '" & apintSyokuzai_From & "'"
		end if
		if (apintSyokuzai_To <> "") then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材CD <= '" & apintSyokuzai_To & "'"
		end if
		'企業食材名称
		if apstrSyokuzai_Nm <> "" then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
		end if
		'Order句
		apstrSQL = apstrSQL & " ORDER BY M_企業食材.企業食材CD "
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call csOutputLogTxt(err.number, "asEditTable(subwin_menu\body.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")
		call asErrorHTML		
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************
	'HTML作成
	%>
	<body>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		%>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		Call asEditNext

		%>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>


<script language="JavaScript">
<!--

// Upd -S- Rev 13.7.9
//function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrBaika,apstrGenka,apstrShinKyuKbn,apstrGyoTenKbn){
function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrBaika,apstrGenka,apstrShinKyuKbn,apstrGyoTenKbn, apintTenkaiFlgVal, apstrTanniNm){
	apintTenkaiFlg = apintTenkaiFlgVal;
// Upd -E- Rev 13.7.9
	parent.close();
	<%=Request("cgstrProc") %>
}
//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************
Dim apintIndex

'Add -S- Rev 13.6.19
Dim apintTenkaiFlgVal	'レシピ展開フラグ
'Add -E- Rev 13.6.19

	%>

	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font>
		</td>
	</tr>
	</table>

	<table WIDTH="300px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="100px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<font color="white">コード</font>
	</td>
	<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
	<%if cint(agstrMenuKbn) = 0 then%>
			<font color="white">メニュー名称</font>
	<%else%>
			<font color="white">食材名称</font>
	<%end if%>
	</td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
'Add -S- Rev 13.6.19
		apintTenkaiFlgVal = 0
		' 半製品の場合
		If CInt(agvalTblData(6, apintIndex)) = 1 Then
'			' 手動生産半製品(ロス管理対象区分 = 1 Or 配送部門CD = 1 Or 配送区分 = 1)、かつG_在庫Fが存在する以外の場合
'			If Not ((CInt(agvalTblData(7, apintIndex)) = 1 Or CInt(agvalTblData(8, apintIndex)) = 1 Or CInt(agvalTblData(9, apintIndex)) = 1) And CCur(agvalTblData(10, apintIndex)) > 0) Then
			' 手動生産半製品(ロス管理対象区分 = 1 Or 配送部門CD = 1)、かつG_在庫Fが存在する以外の場合
			If CCur(agvalTblData(10, apintIndex)) = 0 Then
				If Not ((CInt(agvalTblData(7, apintIndex)) = 1 Or CInt(agvalTblData(8, apintIndex)) = 1)) Then
					apintTenkaiFlgVal = 1
				End If
			End If
		End If
'Add -E- Rev 13.6.19
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="100px" align="right">
<%'Upd -S- Rev 13.7.9 %>
<!--
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>')">
-->
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= apintTenkaiFlgVal %>','<%= agvalTblData(11,apintIndex) %>')">
<%'Upd -E- Rev 13.7.9 %>
				<% = agvalTblData(0,apintIndex) %></a></td>
			<!--食材名称-->
			<td width="200px">
<%'Upd -S- Rev 13.7.9 %>
<!--
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>')">
-->
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= apintTenkaiFlgVal %>','<%= agvalTblData(11,apintIndex) %>')">
<%'Upd -E- Rev 13.7.9 %>
				<% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</table>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています。<br>
	検索をやり直してください。</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asEditBack()
%>
<%'Upd -S- Rev 13.6.19%>
<!--
		<form action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>  &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>  &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>" method="post" name="beforedata" target="fraBody">
-->
		<form action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>  &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>  &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>" method="post" name="beforedata" target="fraBody">
<%'Upd -E- Rev 13.6.19%>
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="SelMenuBmn" value="<% = Request("SelMenuBmn") %>">
		</form>
<%
End Sub
%>
<%
Sub asEditNext()
%>
<%'Upd -S- Rev 13.6.19%>
<!--
		<form action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>  &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>  &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>" method="post" name="nextdata" target="fraBody">
-->
		<form action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>  &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>  &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>" method="post" name="nextdata" target="fraBody">
<%'Upd -E- Rev 13.6.19%>
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="SelMenuBmn" value="<% = Request("SelMenuBmn") %>">
		</form>
<%
End Sub
%>
<%
'Add -S- Rev 13.7.9
function afGetHiduke(ByVal vHaikiDate)
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2013/07/09 Ver 001 版数を001とする  by 福岡
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & Session("wk_ComCD")

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHiduke(body.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "syokuzai")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asNullHTML()
		exit function
	end select
		
	apstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	apstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'対象月度を求める
	call csGetGetudo(vHaikiDate,apstrKessanD,apintGetudoFlg,agstrTaisyoYM)
	
	afGetHiduke = true

End function
'Add -E- Rev 13.7.9
%>
