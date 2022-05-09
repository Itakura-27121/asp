<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.4.18 -->
<%
'************************************************************************
'*  ファイル名  : entry.asp
'*  機能概要    : 単価設定画面を表示
'*  備考        :
'*  更新履歴    : 2010/06/01 Rev 10.6.1 新規作成 by宮本
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 22.4.18  No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_const.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript_furikae.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>単価設定</TITLE>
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
	
	Dim agintTenpoKbn       '店舗区分
	Dim xObjArgument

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
    Dim xObjArgument
    Dim agstrHaisouTenpoCd
    Dim apTankaSeigyoFlg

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
    '振替機能本部単価表示制御ﾌﾗｸﾞ
	apTankaSeigyoFlg = Request.QueryString("cgstrTankaSeigyoFlg")
    '配送店舗CD
    agstrHaisouTenpoCd = Request.QueryString("cgstrHaisouTenpoCd")
    if apTankaSeigyoFlg = 1 then    
        if not(cint(agstrHaisouTenpoCd) = 0) then
            agstrTenpoCd = agstrHaisouTenpoCd
        end if
    end if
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
	
	'店舗区分取得
	if afGetTenpoKbn() = false then exit function

    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True


	'DB接続
	call cfConnectDatabase

	'一括専用SQL
	if SESSION("PROCID") = "TGF310" then

	    apstrSQL = apstrSQL & " SELECT DISTINCT"
	    apstrSQL = apstrSQL & "  [SYOKUZAI].[企業食材CD]"
	    apstrSQL = apstrSQL & " ,[SYOKUZAI].[企業食材名称]"
	    apstrSQL = apstrSQL & " ,[M_単位].[単位名称]"
    
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御なし)の場合
    if apTankaSeigyoFlg = 0 then 
	    if cint(agintTenpoKbn)=2 then
    	    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTanka(agstrKaishibi,0,1) & " AS [単価]"
        else
		    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTanka(agstrKaishibi,1,1) & " AS [単価]"
	    end if
     
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御あり)の場合
     else
        if cint(agintTenpoKbn)=2 then
    	    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,0) & " AS [単価]"
        else
		    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,1) & " AS [単価]"
	    end if
    end if
		apstrSQL = apstrSQL & ",0,0,0"
	    apstrSQL = apstrSQL & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS SYOKUZAI "
	    apstrSQL = apstrSQL & " LEFT JOIN"
	    apstrSQL = apstrSQL &      " (SELECT "
	    apstrSQL = apstrSQL &        "  CASE WHEN 年月='" & agstrTaisyoYM & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	    apstrSQL = apstrSQL &        " ,CASE WHEN 年月='" & agstrTaisyoYM & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	    apstrSQL = apstrSQL &        " ,企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	    apstrSQL = apstrSQL &      " WHERE 企業CD = " & Session("wk_ComCD") 
	    apstrSQL = apstrSQL &      " AND 店舗CD = " & agstrTenpoCd 
	    apstrSQL = apstrSQL &      " AND 部門CD = " & apstrBumonCd
	    apstrSQL = apstrSQL & ") as WK"
	    apstrSQL = apstrSQL & " ON SYOKUZAI.企業CD =  WK.企業CD "
	    apstrSQL = apstrSQL & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	    apstrSQL = apstrSQL & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
	    apstrSQL = apstrSQL & " LEFT JOIN M_単位"
	    apstrSQL = apstrSQL &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	    apstrSQL = apstrSQL & " WHERE"
	    apstrSQL = apstrSQL & " [SYOKUZAI].[企業CD] = " & Session("wk_ComCD")
	    apstrSQL = apstrSQL & " AND [SYOKUZAI].[店舗CD] = " & agstrTenpoCd
	    apstrSQL = apstrSQL & " AND [SYOKUZAI].[企業食材CD] = '" & agstrSyokuzaiCd & "'"
	    apstrSQL = apstrSQL & " AND [SYOKUZAI].[取扱開始日] <= '" & agstrKaishibi & "'"
	    apstrSQL = apstrSQL & " AND [SYOKUZAI].[取扱終了日] > '" & agstrKaishibi & "'"
	    apstrSQL = apstrSQL & " AND NOT ("
	    apstrSQL = apstrSQL & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	    apstrSQL = apstrSQL & "      [SYOKUZAI].[半製品区分] = 1 "
	    apstrSQL = apstrSQL & "     )"

		'Select句 
		'apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称,M_単位.単位名称"
		'店舗単価
		'apstrSQL = apstrSQL & ",(CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
		'apstrSQL = apstrSQL & "            VM_企業店舗食材.配送区分 = 0 THEN "
		'apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		'apstrSQL = apstrSQL & "        (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                   THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END)"
		'apstrSQL = apstrSQL & "                   ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
		'apstrSQL = apstrSQL & "         END) "
		'apstrSQL = apstrSQL & " END) "
		'apstrSQL = apstrSQL & " ELSE "
		'apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 ELSE "
		'apstrSQL = apstrSQL & " (CASE "			'振替単価適用区分による振替単価算出
		'apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		'apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.振替単価適用区分 "
		'apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新振替単価適用区分 END) "
		'apstrSQL = apstrSQL & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		'apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		'apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		'apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		'apstrSQL = apstrSQL & "    END) * (100 + "
		'apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		'apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		'apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		'apstrSQL = apstrSQL & "    )/ 100,3) "
		'apstrSQL = apstrSQL & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		'apstrSQL = apstrSQL & "   ROUND( "		'小数3位で丸め
		'apstrSQL = apstrSQL & "   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "         THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END)"
		'apstrSQL = apstrSQL & "         ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrKaishibi & "'" 
		'apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
		'apstrSQL = apstrSQL & "    END) + "
		'apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		'apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		'apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		'apstrSQL = apstrSQL & "    ,3) "
		'apstrSQL = apstrSQL & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		'apstrSQL = apstrSQL & "       (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrKaishibi & "' "
		'apstrSQL = apstrSQL & "             THEN VM_企業店舗食材.振替単価 "
		'apstrSQL = apstrSQL & "             ELSE VM_企業店舗食材.新振替単価 END) "
		'apstrSQL = apstrSQL & "  END) "
		'apstrSQL = apstrSQL & " END) "
		'apstrSQL = apstrSQL & "END) AS マスタ店舗単価"
		'apstrSQL = apstrSQL & ",0,0,0"
		'From句
		'apstrSQL = apstrSQL & " FROM VM_企業店舗食材 LEFT JOIN M_単位 ON " 
		'apstrSQL = apstrSQL & "VM_企業店舗食材.本部在庫単位=M_単位.単位CD " 
		'Where句
		'apstrSQL = apstrSQL & " WHERE ((VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & ") "
		'apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ") " 
		'apstrSQL = apstrSQL & " AND (VM_企業店舗食材.企業食材CD='" & agstrSyokuzaiCd & "')) " 
		'Order句
		'apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "

	else
	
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
			apstrSQL = apstrSQL & " END) AS 振替店舗単価"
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
		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.店舗CD=" & agstrTenpoCd & ") " 
		apstrSQL = apstrSQL & " AND (VM_企業店舗食材.企業食材CD='" & agstrSyokuzaiCd & "')) " 
		'Order句
		apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "

	end if
		
	Select Case cfMkArraySearchData(apstrSQL,agintTotalData,agvalTblData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(Err.Number,"asEditTable(entry.asp):" & Err.Description, "【SQL】" & apstrSQL, " tanka")
		call asErrorHTML
		exit function		
	case SQL_SUCCESS
	end select

	afEditTable = true

End function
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
'************************************************************************
	dim xFurikaeTanka
	
	if SESSION("PROCID") = "TGF310" then
		'食材振替一括入力より遷移時は、引数で渡した振替単価を表示
		xFurikaeTanka = FormatNumber(agstrTanka,2)
	else
		'食材振替入力より遷移時は、SQLで取得した振替単価を表示
		xFurikaeTanka = FormatNumber(agvalTblData(5,0),2)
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
			<INPUT type="button" value="反映" style="HEIGHT: 25px; WIDTH: 70px"
				onclick="if(asTanka()==true){fncSetValue('<%= agvalTblData(0,0) %>','<%= agvalTblData(1,0) %>','<%= agvalTblData(2,0) %>','<%= agvalTblData(3,0) %>','<%= agvalTblData(4,0) %>','<%= xFurikaeTanka %>','<%= agvalTblData(6,0) %>');};" id=button1 name=btnReflect>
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

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2014/02/21 Rev 10.6.1 新規作成
'************************************************************************
	Dim xstrSql				'SQL文字列
	
	afGetTenpoKbn = false
	
	'店舗区分を抽出
	xstrSql = " SELECT 店舗区分 FROM M_店舗" & _
			  " WHERE 企業CD=" & Session("wk_ComCD") & _
			  "   AND 店舗CD=" & agstrTenpoCd

	Select Case cfGetSearchData(xstrSql,agintTenpoKbn,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetTenpoKbn(entry.asp):" & Err.Description, "【SQL】" & xstrSql, " tanka")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asNullHTML()
		exit function
	end select
		
	afGetTenpoKbn = true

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
	
	//単価変更関数を呼び出す：tgf030/meisai.asp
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
    
    if(e.key === "Enter") {
		return false;
    }    
}

-->
</script>

