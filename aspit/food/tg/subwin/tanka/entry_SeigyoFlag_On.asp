<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.4.18 -->
<%
'************************************************************************
'*  ファイル名  : entry_SeigyoFlag_On.asp
'*  機能概要    : 単価設定画面を表示
'*  備考        : M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御有り)の場合に呼び出される単価設定レイヤ
'*  更新履歴    : Rev 22.4.18 新規作成 by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>

<!--#INCLUDE FILE="../../../common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="entry_common.asp"-->

<%
function afEditTable()
	dim apstrBumonCd			'検索条件・引数(部門ｺｰﾄﾞ)
	dim apintHuriKbn			'検索条件・引数(振替区分)

	dim apstrSQL				'SQL文格納変数	
    Dim xObjArgument
    Dim agstrHaisouTenpoCd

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
    '配送店舗CD
    agstrHaisouTenpoCd = Request.QueryString("cgstrHaisouTenpoCd")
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
	    if cint(agintTenpoKbn)=2 then
    	    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,0) & " AS [単価]"
        else
		    apstrSQL = apstrSQL & " ," & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,1) & " AS [単価]"
	    end if
		apstrSQL = apstrSQL & ",0,0,0"
        if cint(agstrHaisouTenpoCd) = 0 then
	        apstrSQL = apstrSQL & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(Session("wk_ComCD"),agstrTenpoCd,xObjArgument) & ") AS SYOKUZAI "
	    else
    	    apstrSQL = apstrSQL & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(Session("wk_ComCD"),agstrHaisouTenpoCd,xObjArgument) & ") AS SYOKUZAI "
        end if  
        apstrSQL = apstrSQL & " LEFT JOIN"
	    apstrSQL = apstrSQL &      " (SELECT "
	    apstrSQL = apstrSQL &        "  CASE WHEN 年月='" & agstrTaisyoYM & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	    apstrSQL = apstrSQL &        " ,CASE WHEN 年月='" & agstrTaisyoYM & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	    apstrSQL = apstrSQL &        " ,企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	    apstrSQL = apstrSQL &      " WHERE 企業CD = " & Session("wk_ComCD") 
        if cint(agstrHaisouTenpoCd) = 0 then
	        apstrSQL = apstrSQL &      " AND 店舗CD = " & agstrTenpoCd 
	    else
    	    apstrSQL = apstrSQL &      " AND 店舗CD = " & agstrHaisouTenpoCd 
        end if    
        apstrSQL = apstrSQL &      " AND 部門CD = " & apstrBumonCd
	    apstrSQL = apstrSQL & ") as WK"
	    apstrSQL = apstrSQL & " ON SYOKUZAI.企業CD =  WK.企業CD "
	    apstrSQL = apstrSQL & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	    apstrSQL = apstrSQL & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
	    apstrSQL = apstrSQL & " LEFT JOIN M_単位"
	    apstrSQL = apstrSQL &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	    apstrSQL = apstrSQL & " WHERE"
	    apstrSQL = apstrSQL & " [SYOKUZAI].[企業CD] = " & Session("wk_ComCD")
        if cint(agstrHaisouTenpoCd) = 0 then
	        apstrSQL = apstrSQL & " AND [SYOKUZAI].[店舗CD] = " & agstrTenpoCd
    	else
    	    apstrSQL = apstrSQL & " AND [SYOKUZAI].[店舗CD] = " & agstrHaisouTenpoCd
        end if    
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
		call csOutputLogTxt(Err.Number,"asEditTable(entry_SeigyoFlag_On.asp):" & Err.Description, "【SQL】" & apstrSQL, " tanka")
		call asErrorHTML
		exit function		
	case SQL_SUCCESS
	end select

	afEditTable = true

End function
%>
