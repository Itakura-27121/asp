<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : body.asp
'*  機能概要      : 食材一覧画面を表示
'*  備考          :
'*  更新履歴      : 2002/02/13 Rev 1.0.0 版数を001とする
'*                : 2005/04/28 Rev 5.4.28 配送センター対応  by toho大森
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'*                : 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'*                : Rev 13.7.23 初版登録（検索条件追加対応） by森川 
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
	dim apintKeihi				'検索条件（経費科目食材）
	dim apstrBumonCd			'検索条件・引数(部門ｺｰﾄﾞ)
	dim apintHuriKbn			'検索条件・引数(振替区分)
	dim xstrProcId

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

	'経費科目食材
	apintKeihi = cint(Request("hidChkKeihi"))
	
	'引継情報
	agstrKaishibi = Request.QueryString("cgstrKaishibi")
	agstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	apstrBumonCd = Request.QueryString("cgstrBumonCd")
	if Request.QueryString("cgstrHuriKbn") <> "" then
		apintHuriKbn = cint(Request.QueryString("cgstrHuriKbn"))
	else
		apintHuriKbn = 0
	end if
	xstrProcId = Trim(CStr(Request("hidProcID")))
	
	'対象日の月度を求める
	if afGetHiduke() = false then exit sub

'Upd -S- Rev 13.6.19
'	'Select句 
'	apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称,M_単位.単位名称"
'	'店舗単価
'	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'	else
'		apstrSQL = apstrSQL & ","
'	end if
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
'		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'		apstrSQL = apstrSQL & "         END) "
'	if apintHuriKbn <> 0 then	'本部振替時以外
'		apstrSQL = apstrSQL & " END) AS マスタ店舗単価"
'	else 	'本部振替時
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & " ELSE "
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) * (100 + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    )/ 100,3) "
'		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    ,3) "
''		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
''		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "  END) "
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & "END) AS マスタ店舗単価"
'	end if
'	'本部単価
'	if apintHuriKbn = 0 then	'本部振替時
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'	else
'		apstrSQL = apstrSQL & ","
'	end if
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "         END) "
'	if apintHuriKbn <> 0 then	'本部振替時以外
'		apstrSQL = apstrSQL & " END) AS マスタ本部単価"
'	else	'本部振替時
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & " ELSE "
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) * (100 + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    )/ 100,3) "
'		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    ,3) "
''		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
''		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "  END) "
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & "END) AS マスタ本部単価"
'	end if
'	'店舗単価
'	if apintHuriKbn = 0 then	'本部振替時
''		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 THEN "
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'	else
'		apstrSQL = apstrSQL & ","
'	end if
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & "  (CASE WHEN WK.店舗単価 IS NULL "
'		apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
'		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'		apstrSQL = apstrSQL & "              END) "
'		apstrSQL = apstrSQL & "        ELSE WK.店舗単価 END) "
'	if apintHuriKbn <> 0 then	'本部振替時以外
''		apstrSQL = apstrSQL & " END) "
''	if apintHuriKbn = 0 then	'本部振替時
''		apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & " END) AS 振替店舗単価"
'	else
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & " ELSE "
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) * (100 + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    )/ 100,3) "
'		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    ,3) "
''		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
''		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "  END) "
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & "END) AS 振替店舗単価"
'	end if
'	'本部単価
'	if apintHuriKbn = 0 then	'本部振替時
''		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 THEN "
'		apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'		apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
'	else
'		apstrSQL = apstrSQL & ","
'	end if
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & "  (CASE WHEN WK.本部単価 IS NULL "
'		apstrSQL = apstrSQL & "        THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "              END) "
'		apstrSQL = apstrSQL & "        ELSE WK.本部単価 END) "
'	if apintHuriKbn <> 0 then	'本部振替時以外
''		apstrSQL = apstrSQL & " END) "
''	if apintHuriKbn = 0 then	'本部振替時
''		apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & " END) AS 振替本部単価"
'	else	'本部振替時
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & " ELSE "
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
'		apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
'		apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'		apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) * (100 + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    )/ 100,3) "
'		apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
'		apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
'		apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
'		apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'		apstrSQL = apstrSQL & "    END) + "
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "    ,3) "
''		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額)
''		apstrSQL = apstrSQL & "    VM_企業店舗食材.振替単価 END) "
'		apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
'		apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
'		apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
'		apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
'		apstrSQL = apstrSQL & "  END) "
'		apstrSQL = apstrSQL & " END) "
'		apstrSQL = apstrSQL & "END) AS 振替本部単価"
'	end if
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
		If xstrProcId = "GGF060" THEN
			apstrSQL = apstrSQL & ", IsNull(VM_店舗使用食材一覧.規格, '') AS 規格"
		Else
			apstrSQL = apstrSQL & ", '' AS 規格"
		End If
'Upd -E- Rev 13.6.19

'Upd -S- Rev 13.6.19
'	'From句
'	apstrSQL = apstrSQL & " FROM VM_企業店舗食材 LEFT JOIN M_単位 ON " 
'
'	'本部振替時
'	if apintHuriKbn = 0 then
'		apstrSQL = apstrSQL & "VM_企業店舗食材.本部在庫単位=M_単位.単位CD " 
'	else
'		apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & " THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END)=M_単位.単位CD " 
'	end if
'	apstrSQL = apstrSQL & " LEFT JOIN"
'	apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'	apstrSQL = apstrSQL & " THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) as 本部単価"
'	apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'	apstrSQL = apstrSQL & " THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) as 店舗単価"
'	apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
'	apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
'	apstrSQL = apstrSQL & " ON (WK.企業CD = VM_企業店舗食材.企業CD"
'	apstrSQL = apstrSQL & " AND WK.店舗CD = VM_企業店舗食材.店舗CD "
'	apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_企業店舗食材.企業食材CD) "
'	'Where句
'	apstrSQL = apstrSQL & " WHERE ((VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & ") "
'	apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ")) " 
'	if (apintSyokuzai_From <> "") then	'企業食材CD FROM・TO
'		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD >= '" & apintSyokuzai_From & "'"
'	end if
'	if (apintSyokuzai_To <> "") then
'		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD <= '" & apintSyokuzai_To & "'"
'	end if
'	if apstrSyokuzai_Nm <> "" then '企業食材名称
'		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
'	end if
'	'Order句
'	apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "
	'From句
	apstrSQL = apstrSQL & " FROM VM_店舗使用食材一覧 LEFT JOIN M_単位 ON " 

'	'本部振替時
'	if apintHuriKbn = 0 then
'		apstrSQL = apstrSQL & "VM_店舗使用食材一覧.本部在庫単位=M_単位.単位CD " 
'	else
'		apstrSQL = apstrSQL & "(CASE WHEN VM_店舗使用食材一覧.新仕入先開始日>'" & agstrKaishibi & "'" 
'		apstrSQL = apstrSQL & " THEN VM_店舗使用食材一覧.単価単位 ELSE VM_店舗使用食材一覧.新単価単位 END)=M_単位.単位CD " 
'		apstrSQL = apstrSQL & " VM_店舗使用食材一覧.単価単位=M_単位.単位CD " 
'	end if
'	apstrSQL = apstrSQL & " VM_店舗使用食材一覧.単価単位=M_単位.単位CD " 
	apstrSQL = apstrSQL & "   CASE WHEN VM_店舗使用食材一覧.半製品区分 = 1 "
	apstrSQL = apstrSQL & "           THEN VM_店舗使用食材一覧.本部在庫単位 "
	apstrSQL = apstrSQL & "           ELSE VM_店舗使用食材一覧.単価単位 "
	apstrSQL = apstrSQL & "           END = M_単位.単位CD "
	apstrSQL = apstrSQL & " LEFT JOIN"
	apstrSQL = apstrSQL & " (SELECT (CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'	apstrSQL = apstrSQL & " THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) as 本部単価"
'	apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
'	apstrSQL = apstrSQL & " THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) as 店舗単価"
	apstrSQL = apstrSQL & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	apstrSQL = apstrSQL & ",(CASE WHEN '" & agstrTaisyoYM & "'=年月 "
	apstrSQL = apstrSQL & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	apstrSQL = apstrSQL & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	apstrSQL = apstrSQL & " WHERE 部門CD=" & apstrBumonCd & ") as WK"
	apstrSQL = apstrSQL & " ON (WK.企業CD = VM_店舗使用食材一覧.企業CD"
	apstrSQL = apstrSQL & " AND WK.店舗CD = VM_店舗使用食材一覧.店舗CD "
	apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_店舗使用食材一覧.企業食材CD) "
	'経費科目食材が表示されていて「含まない」が選択されているとき
	if apintKeihi = 0 then
		apstrSQL = apstrSQL & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順1 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_科目変換設定_優先順1.企業CD "
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.店舗CD = M_科目変換設定_優先順1.店舗CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順1.部門CD =" & apstrBumonCd
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.大分類CD = M_科目変換設定_優先順1.大分類CD "
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.中分類CD = M_科目変換設定_優先順1.中分類CD "
		apstrSQL = apstrSQL & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順2 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_科目変換設定_優先順2.企業CD "
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.店舗CD = M_科目変換設定_優先順2.店舗CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順2.部門CD =" & apstrBumonCd
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.大分類CD = M_科目変換設定_優先順2.大分類CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順2.中分類CD = 0 "
		apstrSQL = apstrSQL & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順3 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_科目変換設定_優先順3.企業CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順3.店舗CD = 0 "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順3.部門CD =" & 	apstrBumonCd
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.大分類CD = M_科目変換設定_優先順3.大分類CD "
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.中分類CD = M_科目変換設定_優先順3.中分類CD "
		apstrSQL = apstrSQL & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順4 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_科目変換設定_優先順4.企業CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順4.店舗CD = 0 "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順4.部門CD =" & apstrBumonCd
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.大分類CD = M_科目変換設定_優先順4.大分類CD "
		apstrSQL = apstrSQL & " AND		M_科目変換設定_優先順4.中分類CD = 0 "
		apstrSQL = apstrSQL & " LEFT JOIN		M_大分類 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_大分類.企業CD "
		apstrSQL = apstrSQL & " AND		VM_店舗使用食材一覧.大分類CD = M_大分類.大分類CD "
		apstrSQL = apstrSQL & " LEFT JOIN		M_科目 "
		apstrSQL = apstrSQL & " ON		VM_店舗使用食材一覧.企業CD = M_科目.企業CD "
		apstrSQL = apstrSQL & " AND		IsNull(M_科目変換設定_優先順1.変換後科目CD "
		apstrSQL = apstrSQL & " 		, IsNull(M_科目変換設定_優先順2.変換後科目CD "
		apstrSQL = apstrSQL & " 		, IsNull(M_科目変換設定_優先順3.変換後科目CD "
		apstrSQL = apstrSQL & " 		, IsNull(M_科目変換設定_優先順4.変換後科目CD "
		apstrSQL = apstrSQL & " 		, M_大分類.科目CD)))) =	M_科目.科目CD "
	end if
	
	'Where句
	apstrSQL = apstrSQL & " WHERE ((VM_店舗使用食材一覧.企業CD=" & Session("wk_ComCD") & ") "
	apstrSQL = apstrSQL & " AND (VM_店舗使用食材一覧.店舗CD=" & agstrTenpoCd & ")) "
	Select Case xstrProcId
		Case "GGF060"
			'食材   ⇒ ロス管理対象のみ抽出
			'半製品 ⇒ 抽出対象外
			apstrSQL = apstrSQL & " AND VM_店舗使用食材一覧.半製品区分 = 0"
			apstrSQL = apstrSQL & " AND VM_店舗使用食材一覧.ロス管理対象区分 <> 0"
		Case Else
			'食材   ⇒ 全て抽出
			'半製品 ⇒ ロス管理対象のみ抽出 (ただし、配送部門CD <> 0 Or 配送区分 <> 0の場合は抽出)
			apstrSQL = apstrSQL & " AND (   VM_店舗使用食材一覧.半製品区分 = 0"
			apstrSQL = apstrSQL & "      OR VM_店舗使用食材一覧.ロス管理対象区分 <> 0"
			apstrSQL = apstrSQL & "      OR VM_店舗使用食材一覧.配送部門CD <> 0"
			apstrSQL = apstrSQL & "      OR VM_店舗使用食材一覧.配送区分 <> 0"
			apstrSQL = apstrSQL & "     )"
	End Select
	'振替日・・・開始日≦【振替日】＜終了日 であるデータが対象
	apstrSQL = apstrSQL & " AND ((VM_店舗使用食材一覧.開始日<='" & agstrKaishibi & "') " 
	apstrSQL = apstrSQL & " AND (VM_店舗使用食材一覧.終了日 >'" & agstrKaishibi & "')) " 
	if (apintSyokuzai_From <> "") then	'企業食材CD FROM・TO
		apstrSQL = apstrSQL & " and VM_店舗使用食材一覧.企業食材CD >= '" & apintSyokuzai_From & "'"
	end if
	if (apintSyokuzai_To <> "") then
		apstrSQL = apstrSQL & " and VM_店舗使用食材一覧.企業食材CD <= '" & apintSyokuzai_To & "'"
	end if
	if apstrSyokuzai_Nm <> "" then '企業食材名称
		apstrSQL = apstrSQL & " and VM_店舗使用食材一覧.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
	end if
	if apintKeihi = 0 then
		apstrSQL = apstrSQL & " AND M_科目.経費区分 <> 1 "
	end if

	'Order句
	apstrSQL = apstrSQL & " ORDER BY VM_店舗使用食材一覧.企業食材CD "
'Upd -E- Rev 13.6.19
	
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
	<BODY style="overflow-x:hidden;overflow-y:auto;">
	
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

// Upd -S- Rev 13.6.19
//function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrMstTanka,apstrMstTanka_Hnb,apstrTanka,apstrTanka_Hnb){
function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrMstTanka,apstrMstTanka_Hnb,apstrTanka,apstrTanka_Hnb, apintTenkaiFlgVal){
// Upd -E- Rev 13.6.19
//	parent.close();
	if (parent.fraHed.document.frmSearch.hidChkTanka.value == 1){
		//マスタ単価
		apstrTanka = apstrMstTanka
		apstrTanka_Hnb = apstrMstTanka_Hnb
// Add -S- Rev 13.6.19
		apintTenkaiFlg = 0;
// Add -E- Rev 13.6.19
	}
// Add -S- Rev 13.6.19
	else{
		apintTenkaiFlg = apintTenkaiFlgVal;
	}
// Add -E- Rev 13.6.19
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
'*  更新履歴　　　: 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'************************************************************************
Dim apintIndex

'Add -S- Rev 13.6.19
Dim apintTenkaiFlgVal	'レシピ展開フラグ
'Add -E- Rev 13.6.19

	%>

	<table WIDTH="320px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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

	<table WIDTH="320px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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
'Add -S- Rev 13.6.19
		apintTenkaiFlgVal = 0
		' 半製品の場合
		If CInt(agvalTblData(7, apintIndex)) = 1 Then
			' 手動生産半製品(ロス管理対象区分 = 1 Or 配送部門CD <> 0 Or 配送区分 = 1)以外の場合
'			If Not ((CInt(agvalTblData(8, apintIndex)) = 1 Or CInt(agvalTblData(9, apintIndex)) = 1 Or CInt(agvalTblData(10, apintIndex)) = 1) And CCur(agvalTblData(11, apintIndex)) > 0) Then
			If Not ((CInt(agvalTblData(8, apintIndex)) = 1 Or CInt(agvalTblData(9, apintIndex)) <> 0 Or CInt(agvalTblData(10, apintIndex)) = 1)) Then
				apintTenkaiFlgVal = 1
			End If
		End If
'Add -E- Rev 13.6.19
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--食材CD-->
			<TD width=100px align=right>
<%'Upd -S- Rev 13.6.19%>
<!--
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>')">
-->
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>','<%=apintTenkaiFlgVal%>')">
<%'Upd -E- Rev 13.6.19%>
				<% = agvalTblData(0,apintIndex) %></a></TD>
			<!--食材名称-->
			<TD width=200px>
<%'Upd -S- Rev 13.6.19%>
<!--
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>')">
-->
				<%If agvalTblData(12,apintIndex) = "" Then%>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>','<%=apintTenkaiFlgVal%>')">
				<%Else%>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) & "【" & agvalTblData(12,apintIndex) & "】" %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>','<%= agvalTblData(4,apintIndex) %>','<%= agvalTblData(5,apintIndex) %>','<%= agvalTblData(6,apintIndex) %>','<%=apintTenkaiFlgVal%>')">
				<%End If%>
<%'Upd -E- Rev 13.6.19%>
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
%>

<form action="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					  &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					  &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="beforedata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value=2>
	<input type="hidden" name="hidRcdNumber"       value="<% = agintRcdNum %>">
	<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
	<input type="hidden" name="txtFrom"            value="<% = Request("txtFrom") %>">
	<input type="hidden" name="txtTo"              value="<% = Request("txtTo") %>">
	<input type="hidden" name="txtKana"            value="<% = Request("txtKana") %>">
	<input type="hidden" name="hidChkKeihi"        value="<% = Request("hidChkKeihi") %>">
	<input type="hidden" name="hidProcID"          value="<% = Request("hidProcID") %>">
</form>
<%
End Sub
%>
<%
Sub asEditNext()
%>
<form action="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					  &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					  &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="nextdata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value=1>
	<input type="hidden" name="hidRcdNumber"       value=<% = agintRcdNum %>>
	<input type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
	<input type="hidden" name="txtFrom"            value=<% = Request("txtFrom") %>>
	<input type="hidden" name="txtTo"              value=<% = Request("txtTo") %>>
	<input type="hidden" name="txtKana"            value=<% = Request("txtKana") %>>
	<input type="hidden" name="hidChkKeihi"        value="<% = Request("hidChkKeihi") %>">
	<input type="hidden" name="hidProcID"          value="<% = Request("hidProcID") %>">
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

