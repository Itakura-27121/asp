<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->   <!--INCLUDE一括呼び出しファイル-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call asOutputLogTxt("asMain", "ajax.asp", "", "DB接続エラー")
		Response.End
	End If

    '処理振り分け
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_LOAD_SELECT_EIGYOUSHO
	    '営業所セレクトボックス取得
		Call asLoadEigyoushoSelect()
    Case P_CON_PHASE_LOAD_SELECT_KIGYOU
	    '企業セレクトボックス取得
		Call asLoadKigyouSelect()
    Case P_CON_PHASE_LOAD_SELECT_TENPO
	    '店舗セレクトボックス取得
		Call asLoadTenpoSelect()
    Case P_CON_PHASE_LOAD_SELECT_BUMON
	    '部門セレクトボックス取得
		Call asLoadBumonSelect()
    Case P_CON_PHASE_LOAD_SELECT_KAMOKU
	    '科目セレクトボックス取得
		Call asLoadKamokuSelect()
    Case P_CON_PHASE_LOAD_SELECT_HATTYUBUNRUI
	    '発注分類セレクトボックス取得
		Call asLoadHattyuBunruiSelect()
    Case P_CON_PHASE_LOAD_SELECT_DAIBUNRUI
	    '大分類セレクトボックス取得
		Call asLoadDaibunruiSelect()
    Case P_CON_PHASE_LOAD_SELECT_HAISOUPATTERN
	    '配送パターンセレクトボックス取得
		Call asLoadHaisouPatternSelect()
    Case P_CON_PHASE_CHECK_KINGAKU
	    '金額入力チェック
		Call asCheckKingaku()
	End Select

	'DB接続解除
	Call cfCloseDatabase

'************************************************************************
'*	関数名	  : asLoadEigyoushoSelect
'*	機能概要  : 営業所選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadEigyoushoSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_仕入先営業所.営業所CD "
    xSql = xSql & "    , M_仕入先営業所.営業所名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_仕入先営業所  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_仕入先営業所.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "UNION ALL SELECT 0,'未設定'"
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_仕入先営業所.営業所CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadEigyoushoSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = "未設定"
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idEigyoushoSelect" name="selEigyousho" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadKigyouSelect
'*	機能概要  : 企業選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadKigyouSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_企業.企業CD "
    xSql = xSql & "    , M_企業.企業略称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_企業  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    EXISTS(  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              * "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_企業仕入先  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_企業仕入先.企業CD = M_企業.企業CD  "
    xSql = xSql & "            AND M_企業仕入先.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "    )  "

'    xSql = xSql & "    AND EXISTS(  "
'    xSql = xSql & "        SELECT "
'    xSql = xSql & "              'X'  "
'    xSql = xSql & "        FROM "
'    xSql = xSql & "            M_店舗仕入先選択  "
'    xSql = xSql & "        WHERE "
'    xSql = xSql & "            M_店舗仕入先選択.企業CD = M_企業.企業CD  "
'    xSql = xSql & "            AND M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCD")
'    If Session("wk_BrcCD") = "0" Then
'        '営業所選択無しの場合
'        xSql = xSql & "            AND NOT EXISTS(  "
'        xSql = xSql & "                SELECT "
'        xSql = xSql & "                      'X'  "
'        xSql = xSql & "                FROM "
'        xSql = xSql & "                    M_仕入先営業所設定  "
'        xSql = xSql & "                WHERE "
'        xSql = xSql & "                    M_仕入先営業所設定.企業CD = M_企業.企業CD  "
'        xSql = xSql & "                    AND M_仕入先営業所設定.仕入先CD = " & Session("WK_ComCD")
'        xSql = xSql & "                    AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD "
'        xSql = xSql & "            ) "
'    Else
'        '営業所選択している場合
'        xSql = xSql & "            AND EXISTS(  "
'        xSql = xSql & "                SELECT "
'        xSql = xSql & "                      'X'  "
'        xSql = xSql & "                FROM "
'        xSql = xSql & "                    M_仕入先営業所設定  "
'        xSql = xSql & "                WHERE "
'        xSql = xSql & "                    M_仕入先営業所設定.企業CD = M_企業.企業CD  "
'        xSql = xSql & "                    AND M_仕入先営業所設定.仕入先CD = " & Session("WK_ComCD")
'        xSql = xSql & "                    AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD "
'        xSql = xSql & "                    AND M_仕入先営業所設定.営業所CD = " & Session("wk_BrcCD")
'        xSql = xSql & "            ) "
'    End If
'    xSql = xSql & "    ) "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_企業.企業CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadKigyouSelect", "ajax.asp", xSql, "")
			Exit Sub
        Case SQL_DATA_NONE
            Call asTransition_ErrorScreen_Top(P_CON_MSG_KIGYOU_NODATA)
            Exit Sub
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idKigyouSelect" name="selKigyou" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadTenpoSelect
'*	機能概要  : 店舗選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadTenpoSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗.店舗CD "
    xSql = xSql & "    , M_店舗.店舗名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND EXISTS(  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              * "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_店舗詳細  "
    xSql = xSql & "            LEFT JOIN M_企業修正 "
    xSql = xSql & "                ON M_企業修正.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_店舗詳細.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_店舗詳細.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 >= CONVERT(VARCHAR, DATEADD(MONTH,M_企業修正.終了店舗表示期間 * -1,GETDATE()), 111) "
    xSql = xSql & "    )  "
    xSql = xSql & "    AND EXISTS(  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              * "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_企業仕入先  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_企業仕入先.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_企業仕入先.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "    )  "

    xSql = xSql & "    AND EXISTS(  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              * "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_店舗仕入先選択  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_店舗仕入先選択.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "    ) "

    If Request("EigyoushoCode") = "0" Then
        '営業所選択無しの場合
        xSql = xSql & "    AND NOT EXISTS(  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              * "
        xSql = xSql & "        FROM "
        xSql = xSql & "            M_仕入先営業所設定  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            M_仕入先営業所設定.企業CD = M_店舗.企業CD  "
        xSql = xSql & "            AND M_仕入先営業所設定.店舗CD = M_店舗.店舗CD  "
        xSql = xSql & "            AND M_仕入先営業所設定.仕入先CD = " & Session("WK_ComCD")
        xSql = xSql & "    ) "
    Else
        '営業所選択している場合
        xSql = xSql & "    AND EXISTS(  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              * "
        xSql = xSql & "        FROM "
        xSql = xSql & "            M_仕入先営業所設定  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            M_仕入先営業所設定.企業CD = M_店舗.企業CD  "
        xSql = xSql & "            AND M_仕入先営業所設定.店舗CD = M_店舗.店舗CD  "
        xSql = xSql & "            AND M_仕入先営業所設定.仕入先CD = " & Session("WK_ComCD")
        xSql = xSql & "            AND M_仕入先営業所設定.営業所CD = " & Request("EigyoushoCode")
        xSql = xSql & "    )  "
    End If

    xSql = xSql & "UNION ALL SELECT 0,''"

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_店舗.店舗CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadTenpoSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = ""
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idTenpoSelect" name="selTenpo" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadBumonSelect
'*	機能概要  : 部門選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadBumonSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_部門.部門CD "
    xSql = xSql & "    , M_部門.部門名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_部門  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_部門.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND M_部門.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND M_部門.終了日付 >= CONVERT(VARCHAR, DATEADD(MONTH,-1,GETDATE()), 111)  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_部門.部門CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadBumonSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = "選択無し"
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idBumonSelect" name="selBumon" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadKamokuSelect
'*	機能概要  : 科目指定選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadKamokuSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_科目.科目CD "
    xSql = xSql & "    , M_科目.科目名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_科目  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_科目.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND M_科目.集計区分 = 0"
    xSql = xSql & "UNION ALL SELECT 0,'指定無し'"
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_科目.科目CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadKamokuSelect", "ajax.asp", xSql, "")
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

    '取得データが0件の場合('指定無し'のみの場合)
    If xTempCnt = 1 Then
        Call asTransition_ErrorScreen_Meisai(P_CON_MSG_KAMOKU_NODATA)
        Exit Sub
    Else
        Call asResetErrorScreen_Meisai
    End If
%>
	<select id="idKamokuSelect" name="selKamoku" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadHattyuBunruiSelect
'*	機能概要  : 発注分類選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadHattyuBunruiSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_発注分類.発注分類CD "
    xSql = xSql & "    , M_発注分類.発注分類名称 "
    xSql = xSql & "    , 0 AS 表示順  "
    xSql = xSql & "    , CASE M_企業修正.発注分類表示順区分  "
    xSql = xSql & "        WHEN 0 THEN CONVERT(VARCHAR, M_発注分類.発注分類CD)  "
    xSql = xSql & "        ELSE RIGHT('000' + CONVERT(VARCHAR,M_発注分類.発注分類CD),4) "
    xSql = xSql & "        END AS 表示順用発注分類CD  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注分類  "
    xSql = xSql & "    LEFT JOIN M_企業修正  "
    xSql = xSql & "        ON M_企業修正.企業CD = M_発注分類.企業CD  "
    xSql = xSql & "    LEFT JOIN M_発注分類選択  "
    xSql = xSql & "        ON M_発注分類選択.企業CD = M_発注分類.企業CD  "
    xSql = xSql & "        AND M_発注分類選択.店舗CD = M_発注分類.店舗CD  "
    xSql = xSql & "        AND M_発注分類選択.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "        AND M_発注分類選択.発注分類CD = M_発注分類.発注分類CD  "
    xSql = xSql & "        AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 1  "
    If Request("BumonCode") <> "0" Then
        xSql = xSql & "    LEFT JOIN M_部門  "
        xSql = xSql & "        ON M_部門.企業CD = M_発注分類.企業CD  "
        xSql = xSql & "        AND M_部門.店舗CD = M_発注分類.店舗CD  "
        xSql = xSql & "    LEFT JOIN M_部門発注分類選択  "
        xSql = xSql & "        ON M_部門発注分類選択.企業CD = M_発注分類.企業CD  "
        xSql = xSql & "        AND M_部門発注分類選択.店舗CD = M_発注分類.店舗CD  "
        xSql = xSql & "        AND M_部門発注分類選択.部門CD = M_部門.部門CD  "
        xSql = xSql & "        AND M_部門発注分類選択.発注分類CD = M_発注分類.発注分類CD  "
        xSql = xSql & "        AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1  "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_発注分類.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND M_発注分類.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND (  "
    xSql = xSql & "        (  "
    xSql = xSql & "            CASE  "
    xSql = xSql & "                WHEN EXISTS(  "
    xSql = xSql & "                    SELECT "
    xSql = xSql & "                          *  "
    xSql = xSql & "                    FROM "
    xSql = xSql & "                        M_発注分類選択  "
    xSql = xSql & "                    WHERE "
    xSql = xSql & "                        M_発注分類選択.企業CD = " & Request("KigyouCode")
    xSql = xSql & "                        AND M_発注分類選択.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "                        AND M_発注分類選択.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "                )  "
    xSql = xSql & "                THEN 0  "
    xSql = xSql & "                ELSE 1  "
    xSql = xSql & "                END = 1 "
    xSql = xSql & "        )  "
    xSql = xSql & "        OR M_発注分類選択.発注分類CD IS NOT NULL "
    xSql = xSql & "    )  "
    If Request("BumonCode") <> "0" Then
        xSql = xSql & "    AND M_部門.部門CD = " & Request("BumonCode")
        xSql = xSql & "    AND (  "
        xSql = xSql & "        (  "
        xSql = xSql & "            CASE  "
        xSql = xSql & "                WHEN EXISTS(  "
        xSql = xSql & "                    SELECT "
        xSql = xSql & "                          *  "
        xSql = xSql & "                    FROM "
        xSql = xSql & "                        M_部門発注分類選択  "
        xSql = xSql & "                    WHERE "
        xSql = xSql & "                        M_部門発注分類選択.企業CD = " & Request("KigyouCode")
        xSql = xSql & "                        AND M_部門発注分類選択.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "                        AND M_部門発注分類選択.部門CD = " & Request("BumonCode")
        xSql = xSql & "                )  "
        xSql = xSql & "                THEN 0  "
        xSql = xSql & "                ELSE 1  "
        xSql = xSql & "                END = 1 "
        xSql = xSql & "        )  "
        xSql = xSql & "        OR M_部門発注分類選択.発注分類CD IS NOT NULL "
        xSql = xSql & "    )  "
    End If
    xSql = xSql & "UNION ALL  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_業態発注分類.発注分類CD "
    xSql = xSql & "    , '(業態)' + M_業態発注分類.発注分類名称 "
    xSql = xSql & "    , 1 AS 表示順  "
    xSql = xSql & "    , CASE M_企業修正.発注分類表示順区分  "
    xSql = xSql & "        WHEN 0 THEN CONVERT(VARCHAR, M_業態発注分類.発注分類CD)  "
    xSql = xSql & "        ELSE RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4)  "
    xSql = xSql & "        END AS 表示順用発注分類CD  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_業態発注分類  "
    xSql = xSql & "    LEFT JOIN M_企業修正  "
    xSql = xSql & "        ON M_企業修正.企業CD = M_業態発注分類.企業CD  "
    xSql = xSql & "    INNER JOIN M_店舗  "
    xSql = xSql & "        ON M_店舗.企業CD = M_業態発注分類.企業CD  "
    xSql = xSql & "        AND M_店舗.業態CD = M_業態発注分類.業態CD  "
    xSql = xSql & "    LEFT JOIN M_発注分類選択  "
    xSql = xSql & "        ON M_発注分類選択.企業CD = M_業態発注分類.企業CD  "
    xSql = xSql & "        AND M_発注分類選択.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "        AND M_発注分類選択.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "        AND M_発注分類選択.発注分類CD = M_業態発注分類.発注分類CD  "
    xSql = xSql & "        AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 0  "
    If Request("BumonCode") <> "0" Then
        xSql = xSql & "    LEFT JOIN M_部門  "
        xSql = xSql & "        ON M_部門.企業CD = M_業態発注分類.企業CD  "
        xSql = xSql & "        AND M_部門.店舗CD = M_店舗.店舗CD  "
        xSql = xSql & "    LEFT JOIN M_部門発注分類選択  "
        xSql = xSql & "        ON M_部門発注分類選択.企業CD = M_業態発注分類.企業CD  "
        xSql = xSql & "        AND M_部門発注分類選択.店舗CD = M_店舗.店舗CD  "
        xSql = xSql & "        AND M_部門発注分類選択.部門CD = M_部門.部門CD  "
        xSql = xSql & "        AND M_部門発注分類選択.発注分類CD = M_業態発注分類.発注分類CD  "
        xSql = xSql & "        AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0  "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_業態発注分類.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND M_店舗.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND (  "
    xSql = xSql & "        (  "
    xSql = xSql & "            CASE  "
    xSql = xSql & "                WHEN EXISTS(  "
    xSql = xSql & "                    SELECT "
    xSql = xSql & "                          *  "
    xSql = xSql & "                    FROM "
    xSql = xSql & "                        M_発注分類選択  "
    xSql = xSql & "                    WHERE "
    xSql = xSql & "                        M_発注分類選択.企業CD = " & Request("KigyouCode")
    xSql = xSql & "                        AND M_発注分類選択.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "                        AND M_発注分類選択.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "                )  "
    xSql = xSql & "                THEN 0  "
    xSql = xSql & "                ELSE 1  "
    xSql = xSql & "                END = 1 "
    xSql = xSql & "        )  "
    xSql = xSql & "        OR M_発注分類選択.発注分類CD IS NOT NULL "
    xSql = xSql & "    )  "
    If Request("BumonCode") <> "0" Then
        xSql = xSql & "    AND M_部門.部門CD = " & Request("BumonCode")
        xSql = xSql & "    AND (  "
        xSql = xSql & "        (  "
        xSql = xSql & "            CASE  "
        xSql = xSql & "                WHEN EXISTS(  "
        xSql = xSql & "                    SELECT "
        xSql = xSql & "                          *  "
        xSql = xSql & "                    FROM "
        xSql = xSql & "                        M_部門発注分類選択  "
        xSql = xSql & "                    WHERE "
        xSql = xSql & "                        M_部門発注分類選択.企業CD = " & Request("KigyouCode")
        xSql = xSql & "                        AND M_部門発注分類選択.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "                        AND M_部門発注分類選択.部門CD = " & Request("BumonCode")
        xSql = xSql & "                )  "
        xSql = xSql & "                THEN 0  "
        xSql = xSql & "                ELSE 1  "
        xSql = xSql & "                END = 1 "
        xSql = xSql & "        )  "
        xSql = xSql & "        OR M_部門発注分類選択.発注分類CD IS NOT NULL "
        xSql = xSql & "    )  "
    End If
    xSql = xSql & " UNION ALL SELECT 0,'選択無し',0,'0' "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "    表示順 "
    xSql = xSql & "    , 表示順用発注分類CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadHattyuBunruiSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = "選択無し"
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idHattyuBunruiSelect" name="selHattyuBunrui" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadDaibunruiSelect
'*	機能概要  : 大分類選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadDaibunruiSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_大分類.大分類CD "
    xSql = xSql & "    , M_大分類.大分類名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_大分類  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_大分類.企業CD = " & Request("KigyouCode")
    If Request("KamokuCode") <> "0" Then
        xSql = xSql & "    AND M_大分類.科目CD = " & Request("KamokuCode")
    End If
    xSql = xSql & "UNION ALL SELECT 0,'選択無し'"
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_大分類.大分類CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadDaibunruiSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = "選択無し"
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idDaibunruiSelect" name="selDaibunrui" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asLoadHaisouPatternSelect
'*	機能概要  : 配送パターン選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asLoadHaisouPatternSelect()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_仕入先配送ﾊﾟﾀｰﾝ  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "UNION ALL SELECT -1,'選択無し'"
    xSql = xSql & "UNION ALL SELECT 0,'基本配送'"
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadHaisouPatternSelect", "ajax.asp", xSql, "")
			Response.End()
        Case SQL_DATA_NONE
            xTempCnt = 1
            Redim preserve xTempTbl(1,0)
            xTempTbl(0,0) = "0"
            xTempTbl(1,0) = "選択無し"
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<select id="idHaisouPatternSelect" name="selHaisouPattern" style="WIDTH: 100%">
		<%Call csMakeList(xTempTbl, 0, 1, Null, False, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*	関数名	  : asTransition_ErrorScreen_Top
'*	機能概要  : 遷移(エラー画面)(画面全体)
'*	引数	  : vErrorCode:エラーコード
'*	備考	  :
'*	更新履歴  : Rev.12.6.25 新規作成 by 田坂
'************************************************************************
Sub asTransition_ErrorScreen_Top(ByVal vErrorCode)
%>
<script type="text/javascript">
    top.location.href = "error.asp?errorCd=<%= vErrorCode %>&menuFlag=1";
</script>
<%
End Sub

'************************************************************************
'*	関数名	  : asTransition_ErrorScreen_Meisai
'*	機能概要  : 遷移(エラー画面)(明細部)
'*	引数	  : vErrorCode:エラーコード
'*	備考	  :
'*	更新履歴  : Rev.12.6.26 新規作成 by 田坂
'************************************************************************
Sub asTransition_ErrorScreen_Meisai(ByVal vErrorCode)
%>
<script type="text/javascript">
    parent.fraList.location.href = "error.asp?errorCd=<%= vErrorCode %>";

    parent.fraCommand.asjButtonDisabled();
</script>
<%
End Sub

'************************************************************************
'*	関数名	  : asResetErrorScreen_Meisai
'*	機能概要  : エラーをクリア(明細部)
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.26 新規作成 by 田坂
'************************************************************************
Sub asResetErrorScreen_Meisai()
%>
<script type="text/javascript">

    if (parent.fraList.location.href.indexOf('null.asp') == -1) {
        parent.fraCommand.location.href = "command.asp";

        parent.fraList.location.href = "../null.asp";
    }

</script>
<%
End Sub

'************************************************************************
'*	関数名	  : asCheckKingaku
'*	機能概要  : 金額入力チェック
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asCheckKingaku()
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xSiireKingaku
    Dim xTenpoSiireKingaku

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      VM_店舗使用食材単価一覧.本部売価 "
    xSql = xSql & "    , VM_店舗使用食材単価一覧.店舗売価  "
    xSql = xSql & "FROM "
    xSql = xSql & "    VM_店舗使用食材単価一覧  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    VM_店舗使用食材単価一覧.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.業者食材CD = '" & Request("GyoushaShokuzaiCode") & "'  "
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.開始日 <= '" & Request("Nouhinbi") & "'  "
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.終了日 > '" & Request("Nouhinbi") & "'  "
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.取扱開始日 <= '" & Request("Nouhinbi") & "'  "
    xSql = xSql & "    AND VM_店舗使用食材単価一覧.取扱終了日 >= '" & Request("Nouhinbi") & "' "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG,SQL_DATA_NONE
			Call asOutputLogTxt("asCheckKingaku", "ajax.asp", xSql, "")
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

    xSiireKingaku = xTempTbl(0,0) * Request("SyukkaSuuryou")
    xTenpoSiireKingaku = xTempTbl(1,0) * Request("SyukkaSuuryou")

    If (xSiireKingaku > 99999999) Or (xTenpoSiireKingaku > 99999999) Then
%>
        <script type="text/javascript">
            $("#" + '<%=Request("TextId") %>').val('');
            $("#" + '<%=Request("LabelId") %>').text('0');
            $("#" + '<%=Request("UpdateFlag") %>').val('');
            $("#" + '<%=Request("TextId") %>').focus();
            alert('金額の制限を越えています');
        </script>
<%
    End If

End Sub
%>