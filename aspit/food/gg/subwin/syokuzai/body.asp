<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: body.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材一覧画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/13 Rev 1.0.0 版数を001とする
'*  　　　　　　　: 2005/04/28 Rev 5.4.28 配送センター対応  by toho大森
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->


<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngKigyoCd		'検索条件・引数(企業CD)
	dim agstrKaishibi		'検索条件・引数(仕入先開始日)
	dim agstrTenpoCd		'検索条件・引数(店舗ｺｰﾄﾞ)
	dim agstrTaisyoYM		'検索条件・引数(対象年月)
	
	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
	<BODY>
	</BODY>
	</HTML>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apintSyokuzai_From		'検索条件(食材CDFROM)
	dim apintSyokuzai_To		'検索条件(食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(食材名称)
	dim apstrBumonCd			'検索条件・引数(部門ｺｰﾄﾞ)
	dim apintHuriKbn			'検索条件・引数(振替区分)

	dim apstrSQL				'SQL文格納変数
	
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
	agstrKaishibi = Request.QueryString("cgstrKaishibi")
	agstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	apstrBumonCd = Request.QueryString("cgstrBumonCd")
	if Request.QueryString("cgstrHuriKbn") <> "" then
		apintHuriKbn = cint(Request.QueryString("cgstrHuriKbn"))
	else
		apintHuriKbn = 0
	end if	

	'対象日の月度を求める
	if afGetHiduke() = false then exit sub

	'Select句 
	apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称,M_単位.単位名称"
	'店舗単価
	if apintHuriKbn = 0 then	'本部振替時
		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
	else
		apstrSQL = apstrSQL & ","
	end if
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
		apstrSQL = apstrSQL & "         END) "
	if apintHuriKbn <> 0 then	'本部振替時以外
		apstrSQL = apstrSQL & " END) AS マスタ店舗単価"
	else 	'本部振替時
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & " ELSE "
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) * (100 + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    )/ 100,3) "
		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    ,3) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
'		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "  END) "
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & "END) AS マスタ店舗単価"
	end if
	'本部単価
	if apintHuriKbn = 0 then	'本部振替時
		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
	else
		apstrSQL = apstrSQL & ","
	end if
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "         END) "
	if apintHuriKbn <> 0 then	'本部振替時以外
		apstrSQL = apstrSQL & " END) AS マスタ本部単価"
	else	'本部振替時
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & " ELSE "
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) * (100 + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    )/ 100,3) "
		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    ,3) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
'		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "  END) "
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & "END) AS マスタ本部単価"
	end if
	'店舗単価
	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 THEN "
		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
	else
		apstrSQL = apstrSQL & ","
	end if
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & "  (CASE WHEN WK.店舗単価 IS NULL "
		apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
		apstrSQL = apstrSQL & "              END) "
		apstrSQL = apstrSQL & "        ELSE WK.店舗単価 END) "
	if apintHuriKbn <> 0 then	'本部振替時以外
'		apstrSQL = apstrSQL & " END) "
'	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & " END) AS 振替店舗単価"
	else
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & " ELSE "
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) * (100 + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    )/ 100,3) "
		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    ,3) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
'		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "  END) "
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & "END) AS 振替店舗単価"
	end if
	'本部単価
	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 THEN "
		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
	else
		apstrSQL = apstrSQL & ","
	end if
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & "  (CASE WHEN WK.本部単価 IS NULL "
		apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "              END) "
		apstrSQL = apstrSQL & "        ELSE WK.本部単価 END) "
	if apintHuriKbn <> 0 then	'本部振替時以外
'		apstrSQL = apstrSQL & " END) "
'	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & " END) AS 振替本部単価"
	else	'本部振替時
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & " ELSE "
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) * (100 + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    )/ 100,3) "
		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		apstrSQL = apstrSQL & "    END) + "
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "    ,3) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
'		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "  END) "
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & "END) AS 振替本部単価"
	end if

	'From句
	apstrSQL = apstrSQL & " FROM VM_企業店舗食材 LEFT JOIN M_単位 ON " 

	'本部振替時
	if apintHuriKbn = 0 then
		apstrSQL = apstrSQL & "VM_企業店舗食材.本部在庫単位=M_単位.単位CD " 
	else
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & " THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END)=M_単位.単位CD " 
	end if
	apstrSQL = apstrSQL & " LEFT JOIN"
	apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & agstrTaisyoYM & "'=年月 "
	apstrSQL = apstrSQL & " THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) as 本部単価"
	apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
	apstrSQL = apstrSQL & " THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) as 店舗単価"
	apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
	apstrSQL = apstrSQL & " ON (WK.企業CD = VM_企業店舗食材.企業CD"
	apstrSQL = apstrSQL & " AND WK.店舗CD = VM_企業店舗食材.店舗CD "
	apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_企業店舗食材.企業食材CD) "
	'Where句
	apstrSQL = apstrSQL & " WHERE ((VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & ") "
	apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ")) " 
	if (apintSyokuzai_From <> "") then	'企業食材CD FROM・TO
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD >= '" & apintSyokuzai_From & "'"
	end if
	if (apintSyokuzai_To <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD <= '" & apintSyokuzai_To & "'"
	end if
	if apstrSyokuzai_Nm <> "" then '企業食材名称
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
	end if
	'Order句
	apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL,SQL_NG
	'DBエラー時の処理
		Call csOutputLogTxt(err.number, "asEditTable(body.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "syokuzai")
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
	<BODY>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		Call asEditNext

		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	end select %>


<script language="JavaScript">
<!--

function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrMstTanka,apstrMstTanka_Hnb,apstrTanka,apstrTanka_Hnb){
//	parent.close();
	if (parent.fraHed.document.frmSearch.hidChkTanka.value == 1){
		//マスタ単価
		apstrTanka = apstrMstTanka
		apstrTanka_Hnb = apstrMstTanka_Hnb
	}

	<%=Request("cgstrProc") %>
	self.window.focus();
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

	%>

	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = agintTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>

	<table WIDTH="300px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=100px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>コード</FONT>
	</TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>食材略称</FONT>
	</TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--食材CD-->
			<TD width=100px align=right>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>')">
				<% = agvalTblData(0,apintIndex) %></a></TD>
			<!--食材名称-->
			<TD width=200px>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>')">
				<% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
		</TR>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</TABLE>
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
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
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
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>処理がタイムアウトになりました<br>時間をおいて再度実行してください</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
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
	Call asEditPageMove(2)
End Sub

Sub asEditNext()
	Call asEditPageMove(1)
End Sub

Sub asEditPageMove(xHoukou)
	Dim xstrAction
	Dim xstrFormName
	xstrAction = ""
	xstrAction = xstrAction & "body.asp"
	xstrAction = xstrAction & "?cgstrKaishibi=" & Trim(Request.QueryString("cgstrKaishibi"))
	xstrAction = xstrAction & "&cgstrTenpoCd="  & Trim(Request.QueryString("cgstrTenpoCd"))
	xstrAction = xstrAction & "&cgstrBumonCd="  & Trim(Request.QueryString("cgstrBumonCd"))
	xstrAction = xstrAction & "&cgstrHuriKbn="  & Trim(Request.QueryString("cgstrHuriKbn"))
	xstrAction = xstrAction & "&cgstrProc="     & Trim(Request.QueryString("cgstrProc"))
	If xHoukou = 1 Then
		xstrFormName = "nextdata"
	Else
		xstrFormName = "beforedata"
	End If
%>
<form action="<%=xstrAction%>" method="post" name="<%=xstrFormName%>" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value="<%=xHoukou%>">
	<input type="hidden" name="hidRcdNumber"       value="<%=agintRcdNum %>">
	<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList") %>">
	<input type="hidden" name="txtFrom"            value="<%=Request("txtFrom") %>">
	<input type="hidden" name="txtTo"              value="<%=Request("txtTo") %>">
	<input type="hidden" name="txtKana"            value="<%=Request("txtKana") %>">
</form>
<%
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/04 Ver 001 版数を001とする  by 中本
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
	call csGetGetudo(agstrKaishibi,apstrKessanD,apintGetudoFlg,agstrTaisyoYM)
	
	afGetHiduke = true

End function
%>

