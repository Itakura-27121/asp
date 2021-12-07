<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : entry.asp
'*  機能概要    : 単価設定画面を表示
'*  備考        :
'*  更新履歴    : 2010/06/01 Rev 10.6.1 新規作成 by宮本
'*              : 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript.asp"-->	<%' Add Rev 13.6.19%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>単価設定</TITLE>
<!-- Revision 10.6.1 -->
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>

<%
	
	Dim agvalTblData()		'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agstrKaishibi		'単価取得条件・引数(仕入先開始日)
	Dim agstrTenpoCd		'単価取得条件・引数(店舗ｺｰﾄﾞ)
	Dim agstrTaisyoYM		'単価取得条件・引数(対象年月)
	Dim agstrSyokuzaiCd		'単価取得条件・引数(企業食材CD)
	Dim agstrRowCnt			'単価取得条件・引数(カウント)
	Dim agstrTanka			'単価取得条件・引数(単価)

	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'単価データ取得
	if (afEditTable=false) then
		exit sub
	end if
		
	'HTML作成
	call asEditHTML()
	
end sub
%>

<%
function afEditTable()
	dim apstrBumonCd			'検索条件・引数(部門ｺｰﾄﾞ)
	dim apintHuriKbn			'検索条件・引数(振替区分)

	dim apstrSQL				'SQL文格納変数	

'Add -S- Rev 13.6.19
	dim xShimeNengatsu			'締年月	
'Add -S- Rev 13.6.19

	afEditTable = False

	'引継情報
	'振替日
	agstrKaishibi = Request.QueryString("cgstrKaishibi")
	'店舗CD
	agstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	'部門CD
	apstrBumonCd = Request.QueryString("cgstrBumonCd")
	'食材CD
	agstrSyokuzaiCd = Request.QueryString("cgstrSyokuzaiCd")
	'振替区分
	if Request.QueryString("cgstrHuriKbn") <> "" then
		apintHuriKbn = cint(Request.QueryString("cgstrHuriKbn"))
	else
		apintHuriKbn = 0
	end if	
	'カウント
	agstrRowCnt = Request.QueryString("cgstrRowCnt")
	'振替単価
	if Request.QueryString("cgstrTanka") <> "" then
		agstrTanka = ccur(Request.QueryString("cgstrTanka"))
	else
		agstrTanka = 0
	end if	

	'対象日の月度を求める
	if afGetHiduke() = false then exit function

'Add -S- Rev 13.6.19
	If afGetShimeNengatsu(xShimeNengatsu) = False Then Exit Function
'Add -S- Rev 13.6.19

	'一括専用SQL
	if SESSION("PROCID") = "GGF310" then
	
		'Select句 
		apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称,M_単位.単位名称"
		'店舗単価
		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
		apstrSQL = apstrSQL & "         END) "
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
		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		apstrSQL = apstrSQL & "  END) "
		apstrSQL = apstrSQL & " END) "
		apstrSQL = apstrSQL & "END) AS マスタ店舗単価"
		apstrSQL = apstrSQL & ",0,0,0"
		'From句
		apstrSQL = apstrSQL & " FROM VM_企業店舗食材 LEFT JOIN M_単位 ON " 
		apstrSQL = apstrSQL & "VM_企業店舗食材.本部在庫単位=M_単位.単位CD " 
		'Where句
		apstrSQL = apstrSQL & " WHERE ((VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & ") "
		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ") " 
		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.企業食材CD='" & agstrSyokuzaiCd & "')) " 
		'Order句
		apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "

	else
	
'Upd -S- Rev 13.6.19
'		'Select句 
'		apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称,M_単位.単位名称"
'		'店舗単価
'		if apintHuriKbn = 0 then	'本部振替時
'			apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'			apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'		else
'			apstrSQL = apstrSQL & ","
'		end if
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
'			apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'			apstrSQL = apstrSQL & "         END) "
'		if apintHuriKbn <> 0 then	'本部振替時以外
'			apstrSQL = apstrSQL & " END) AS マスタ店舗単価"
'		else 	'本部振替時
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & " ELSE "
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'			apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'			apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) * (100 + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    )/ 100,3) "
'			apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    ,3) "
'			apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "  END) "
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & "END) AS マスタ店舗単価"
'		end if
'		'本部単価
'		if apintHuriKbn = 0 then	'本部振替時
'			apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'			apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'		else
'			apstrSQL = apstrSQL & ","
'		end if
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "         END) "
'		if apintHuriKbn <> 0 then	'本部振替時以外
'			apstrSQL = apstrSQL & " END) AS マスタ本部単価"
'		else	'本部振替時
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & " ELSE "
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'			apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'			apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) * (100 + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    )/ 100,3) "
'			apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    ,3) "
'			apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "  END) "
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & "END) AS マスタ本部単価"
'		end if
'		'店舗単価
'		if apintHuriKbn = 0 then	'本部振替時
'			apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'			apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'		else
'			apstrSQL = apstrSQL & ","
'		end if
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & "  (CASE WHEN WK.店舗単価 IS NULL "
'			apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
'			apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'			apstrSQL = apstrSQL & "              END) "
'			apstrSQL = apstrSQL & "        ELSE WK.店舗単価 END) "
'		if apintHuriKbn <> 0 then	'本部振替時以外
'			apstrSQL = apstrSQL & " END) AS 振替店舗単価"
'		else 	'本部振替時
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & " ELSE "
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'			apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'			apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) * (100 + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    )/ 100,3) "
'			apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    ,3) "
'			apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "  END) "
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & "END) AS 振替店舗単価"
'		end if
'		'本部単価
'		if apintHuriKbn = 0 then	'本部振替時
'			apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'			apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'		else
'			apstrSQL = apstrSQL & ","
'		end if
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & "  (CASE WHEN WK.本部単価 IS NULL "
'			apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "              END) "
'			apstrSQL = apstrSQL & "        ELSE WK.本部単価 END) "
'		if apintHuriKbn <> 0 then	'本部振替時以外
'			apstrSQL = apstrSQL & " END) AS 振替本部単価"
'		else	'本部振替時
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & " ELSE "
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'			apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'			apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'			apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) * (100 + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    )/ 100,3) "
'			apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'			apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'			apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'			apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'			apstrSQL = apstrSQL & "    END) + "
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "    ,3) "
'			apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'			apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'			apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'			apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'			apstrSQL = apstrSQL & "  END) "
'			apstrSQL = apstrSQL & " END) "
'			apstrSQL = apstrSQL & "END) AS 振替本部単価"
'		end if
		'Select句 
		apstrSQL = "SELECT DISTINCT"
		apstrSQL = apstrSQL & "  VM_店舗使用食材一覧.企業食材CD"
		apstrSQL = apstrSQL & ", VM_店舗使用食材一覧.企業食材名称"
		apstrSQL = apstrSQL & ", M_単位.単位名称"
		apstrSQL = apstrSQL & "," & cfGetSqlMasterTanka(apintHuriKbn, 1, 0, agstrKaishibi) & " AS マスタ店舗単価"
		apstrSQL = apstrSQL & "," & cfGetSqlMasterTanka(apintHuriKbn, 0, 0, agstrKaishibi) & " AS マスタ本部単価"
		apstrSQL = apstrSQL & "," & cfGetSqlMasterTanka(apintHuriKbn, 1, 1, agstrKaishibi) & " AS 振替店舗単価"
		apstrSQL = apstrSQL & "," & cfGetSqlMasterTanka(apintHuriKbn, 0, 1, agstrKaishibi) & " AS 振替本部単価"
		apstrSQL = apstrSQL & ", VM_店舗使用食材一覧.半製品区分"
		apstrSQL = apstrSQL & ", VM_店舗使用食材一覧.ロス管理対象区分"
		apstrSQL = apstrSQL & ", VM_店舗使用食材一覧.配送部門CD"
		apstrSQL = apstrSQL & ", VM_店舗使用食材一覧.配送区分"
		apstrSQL = apstrSQL & ", ISNULL(WK.店舗単価, 0)"
'Upd -E- Rev 13.6.19

'Upd -S- Rev 13.6.19
'		'From句
'		apstrSQL = apstrSQL & " FROM VM_企業店舗食材 LEFT JOIN M_単位 ON " 
'
'		'本部振替時
'		if apintHuriKbn = 0 then
'			apstrSQL = apstrSQL & "VM_企業店舗食材.本部在庫単位=M_単位.単位CD " 
'		else
'			apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & " THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END)=M_単位.単位CD " 
'		end if
'		apstrSQL = apstrSQL & " LEFT JOIN"
'		apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'		apstrSQL = apstrSQL & " THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) as 本部単価"
'		apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'		apstrSQL = apstrSQL & " THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) as 店舗単価"
'		apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
'		apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
'		apstrSQL = apstrSQL & " ON (WK.企業CD = VM_企業店舗食材.企業CD"
'		apstrSQL = apstrSQL & " AND WK.店舗CD = VM_企業店舗食材.店舗CD "
'		apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_企業店舗食材.企業食材CD) "
'		'Where句
'		apstrSQL = apstrSQL & " WHERE ((VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & ") "
'		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ") " 
'		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.企業食材CD='" & agstrSyokuzaiCd & "')) " 
'		'Order句
'		apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "
		'From句
		apstrSQL = apstrSQL & " FROM VM_店舗使用食材一覧 LEFT JOIN M_単位 ON " 

'		'本部振替時
'		if apintHuriKbn = 0 then
'			apstrSQL = apstrSQL & "VM_店舗使用食材一覧.本部在庫単位=M_単位.単位CD " 
'		else
'			apstrSQL = apstrSQL & "(CASE WHEN VM_店舗使用食材一覧.新仕入先開始日>'" & agstrKaishibi & "'" 
'			apstrSQL = apstrSQL & " THEN VM_店舗使用食材一覧.単価単位 ELSE VM_店舗使用食材一覧.新単価単位 END)=M_単位.単位CD " 
'		end if
		apstrSQL = apstrSQL & "VM_店舗使用食材一覧.本部在庫単位=M_単位.単位CD " 
		apstrSQL = apstrSQL & " LEFT JOIN"
		apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & xShimeNengatsu & "'=年月 "
		apstrSQL = apstrSQL & " THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) as 本部単価"
		apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
		apstrSQL = apstrSQL & " THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) as 店舗単価"
		apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
		apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
		apstrSQL = apstrSQL & " ON (WK.企業CD = VM_店舗使用食材一覧.企業CD"
		apstrSQL = apstrSQL & " AND WK.店舗CD = VM_店舗使用食材一覧.店舗CD "
		apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_店舗使用食材一覧.企業食材CD) "
		'Where句
		apstrSQL = apstrSQL & " WHERE ((VM_店舗使用食材一覧.企業CD=" & Session("wk_ComCD") & ") "
		apstrSQL = apstrSQL & " AND (VM_店舗使用食材一覧.店舗CD=" & agstrTenpoCd & ") " 
		apstrSQL = apstrSQL & " AND (VM_店舗使用食材一覧.企業食材CD='" & agstrSyokuzaiCd & "') " 
		'	振替日・・・開始日≦【振替日】＜終了日 であるデータが対象
		apstrSQL = apstrSQL & " AND ((VM_店舗使用食材一覧.開始日<='" & agstrKaishibi & "') " 
		apstrSQL = apstrSQL & " AND (VM_店舗使用食材一覧.終了日 >'" & agstrKaishibi & "'))) " 
		'Order句
		apstrSQL = apstrSQL & " ORDER BY VM_店舗使用食材一覧.企業食材CD "
'Upd -E- Rev 13.6.19

	end if
		
	Select Case cfMkArraySearchData(apstrSQL,agintTotalData,agvalTblData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(Err.Number,"asEditTable(entry.asp):" & Err.Description, "【SQL】" & apstrSQL, " tanka")
		call asErrorHTML
		exit function		
	case SQL_SUCCESS
	end select

'Add -S- Rev 13.6.19
	' 半製品の場合
	If CInt(agvalTblData(7, 0)) = 1 Then
		' 手動生産半製品(ロス管理対象区分 = 1 Or 配送部門CD = 1 Or 配送区分 = 1)、かつG_在庫Fが存在する以外の場合
		If Not ((CInt(agvalTblData(8, 0)) = 1 Or CInt(agvalTblData(9, 0)) = 1 Or CInt(agvalTblData(10, 0)) = 1) And CCur(agvalTblData(11, 0)) > 0) Then
			If cfGetTenkaiTanka(apintHuriKbn, agstrKaishibi, xShimeNengatsu, Session("wk_ComCD"), agstrTenpoCd, apstrBumonCd, agstrSyokuzaiCd, agvalTblData(5,0)) = False Then Exit Function
		End If 
	End If
'Add -E- Rev 13.6.19

	afEditTable = true

End function
%>

<%
function afGetShimeNengatsu(ByRef rShimeNengetsu)
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu()
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Ver 001 版数を001とする  by 福岡
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetShimeNengatsu = false

    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & Session("wk_ComCD")

    select case cfGetSearchData(apstrSQL,rShimeNengetsu,true)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        rShimeNengetsu = ""
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetShimeNengatsu(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    afGetShimeNengatsu = true

end function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 単価データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成  by 宮本
'*  更新履歴　: 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'************************************************************************
	dim xFurikaeTanka
' Add -S- Rev 13.6.19
	dim xFurikaeTankaNoFmt
' Add -E- Rev 13.6.19
	
	if SESSION("PROCID") = "GGF310" then
		'食材振替一括入力より遷移時は、引数で渡した振替単価を表示
		xFurikaeTanka = FormatNumber(agstrTanka,2)
' Add -S- Rev 13.6.19
		xFurikaeTankaNoFmt = agstrTanka
' Add -E- Rev 13.6.19
	else
		'食材振替入力より遷移時は、SQLで取得した振替単価を表示
		xFurikaeTanka = FormatNumber(agvalTblData(5,0),2)
' Add -S- Rev 13.6.19
		xFurikaeTankaNoFmt = agvalTblData(5,0)
' Add -E- Rev 13.6.19
	end if
	
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM name="frmTanaka" target="fraBody">
	<table WIDTH="200px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>  align="center">
	</TABLE>
			
	<table WIDTH="200px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="0" name="rdoTanka" onclick="hidTanka.value=0" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">振替単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<% = xFurikaeTanka %></a></TD>
			</td>
			<input type="hidden" name="hidFurikaeTanka" value=<% = FormatNumber(agvalTblData(3,0),2) %>>
		</tr>
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="1" name="rdoTanka" onclick="hidTanka.value=1" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">マスタ単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<% = FormatNumber(agvalTblData(3,0),2) %></a></TD>
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="2" name="rdoTanka" onclick="hidTanka.value=2" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">入力単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<input name="txtInputTanka" style="text-align:right" style="WIDTH:100%" maxlength="10" onKeyPress="return asSubmitStop(event);">
			</td>
		</tr>
		<input type="hidden" name="hidTanka" value="0">
	</TABLE>
	<table width="100%">
		<tr>
			<td align="left">
<%' Upd -S- Rev 13.6.19 %>
<!--
			<INPUT type="button" value="反映" style="HEIGHT: 25px; WIDTH: 70px"
				onclick="if(asTanka()==true){fncSetValue('<%= agvalTblData(0,0) %>','<%= agvalTblData(1,0) %>','<%= agvalTblData(2,0) %>','<%= agvalTblData(3,0) %>','<%= agvalTblData(4,0) %>','<%= xFurikaeTanka %>','<%= agvalTblData(6,0) %>');};" id=button1 name=btnReflect>
-->
			<INPUT type="button" value="反映" style="HEIGHT: 25px; WIDTH: 70px"
				onclick="if(asTanka()==true){fncSetValue('<%= agvalTblData(0,0) %>','<%= agvalTblData(1,0) %>','<%= agvalTblData(2,0) %>','<%= agvalTblData(3,0) %>','<%= agvalTblData(4,0) %>','<%= xFurikaeTankaNoFmt %>','<%= agvalTblData(6,0) %>');};" id=button1 name=btnReflect>
<%' Upd -E- Rev 13.6.19 %>
			</td>
			<td align="right">
			<INPUT type=button value=閉じる name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
				onclick="parent.close()">
			</td>
		</tr>
	</table>
	</FORM>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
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
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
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
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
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
		call csOutputLogTxt(Err.Number,"afGetHiduke(entry.asp):" & Err.Description, "【SQL】" & apstrSql, " tanka")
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

<script language="JavaScript">
<!--

//入力単価チェック
function asTanka()
{

	//必須チェック
    if (afIsRadioChk()==false){
        return false;
    }
	
    //数値チェック
    if (afIsNumeric(frmTanaka.txtInputTanka,7,2,false)==false){
        return false;
    }
	
    return true;
}

//反映ボタン押下時、呼出関数
function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrMstTanka,apstrMstTanka_Hnb,apstrTanka,apstrTanka_Hnb)
{
	//設定された単価をセットする
	if (frmTanaka.hidTanka.value == 1){
		//マスタ単価
		apstrTanka = apstrMstTanka
		apstrTanka_Hnb = apstrMstTanka_Hnb
	}else if (frmTanaka.hidTanka.value == 2){
		//入力単価
		apstrTanka = frmTanaka.txtInputTanka.value
	}
	
	//単価変更関数を呼び出す：ggf030/meisai.asp
	//引数：変更対象データ行、店舗単価、本部単価
	parent.opener.parent.fraMeisai.asChgFurikaeTanka(<%=agstrRowCnt%>,apstrTanka,apstrTanka_Hnb);
	
	window.close();
}

//必須チェック
function afIsRadioChk()
{
	var idx;
	var chkFlg;

	chkFlg = 0;

	//必須チェック
	for (idx=0;idx<3;idx++) {
		if (frmTanaka.rdoTanka[idx].checked==true){
			chkFlg = 1;
		}
	}

	if (chkFlg==0){
	    alert("単価を選択してください");
		return false;
	}
	
    return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数
	
	//入力単価未チェックの場合は以降のチェックは行わない
	if (frmTanaka.hidTanka.value!=2){
	    return true;
	}
	
    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                alert("正しい数値を入力してください");
                obj.focus();
                obj.select();
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                alert("正しい数値を入力してください");
                obj.focus();
                obj.select();
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            alert("規定以上の数値を入力しています");
            obj.focus();
            obj.select();
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            alert("規定以上の数値を入力しています");
            obj.focus();
            obj.select();
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

//Enter押下時のsubmitキャンセル関数
function asSubmitStop(e)
{
    if(!e) var e = window.event;
    
    if(e && e.key === "Enter") {
		return false;
    }    
}

-->
</script>

