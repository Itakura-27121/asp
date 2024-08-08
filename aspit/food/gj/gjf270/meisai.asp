<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : Rev.12.6.22 新規作成 by 田坂
'*              : Rev.13.2.8 数量入力後すぐにページ遷移使用とすると出来ないバグ修正 by 鈴木
'*              : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Dim xButtonDisplayDivision      'ボタン表示区分
Dim xSearchStartRecordNumber    '検索開始レコード位置
Dim xMeisaiDataCount            '明細件数
Dim xMeisaiData()               '明細データ

'    If Session("ComType") = "" Then
'        Call asClose_WateScreen(False)
'    End If
    
	'セッションチェック
	If Not(cfSessionChk) Then
		Response.End
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		'エラーログ
        Call asOutputLogTxt("Main","meisai.asp","","")
		Response.End
	End If

    '買掛締チェック
    If afIsKaikakeSimeZumi Then
        Response.End
    End If

    If afIsSearch Then
        '検索時だけワーク登録
        If Not afInsertWorkTable Then
            Response.End
        End If
    Else
        'ページ遷移時or更新時はワーク更新
        If Not afUpdateWorkTable Then
            Response.End
        End If
    End If

    If afIsUpdate Then
        '更新ボタン押下時
        '伝票作成
        If Not afMakeDenpyou Then
            Response.End
        End If

        '更新完了メッセージ表示
        Call asTransition_ErrorScreen(P_CON_MSG_KOUSINKANRYOU)
    Else
        '検索orページ遷移時

        '検索開始位置をセット
        xSearchStartRecordNumber = Request("hidSearchStartRecordNumber")

	    'データ取得
	    If Not afGetMeisaiFromWorkTable(xButtonDisplayDivision,xSearchStartRecordNumber,xMeisaiDataCount,xMeisaiData) then
		    Response.End
	    End If

        'Html生成
        Call asCreateHtml(xButtonDisplayDivision,xSearchStartRecordNumber,xMeisaiDataCount,xMeisaiData)
    End If

	
	'DB切断
	Call cfCloseDatabase

'************************************************************************
'*	関数名	  : afIsKaikakeSimeZumi
'*	機能概要  : 買掛締済判断
'*	引数	  : 無し
'*	戻り値    : True:買掛締済み、False:買掛締前
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afIsKaikakeSimeZumi()
Dim xSql
Dim xKaikakeSimeNengetubi

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      ISNULL(MAX(VJ_買掛締.買掛締年月日), '0000/00/00') AS 買掛締年月日 "
    xSql = xSql & "FROM "
    xSql = xSql & "    VJ_買掛締  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    VJ_買掛締.企業CD = " & Request("selKigyou")
    xSql = xSql & "    AND VJ_買掛締.仕入先CD = " & Session("WK_ComCD")

	'SQL実行
	Select Case cfGetSearchData(xSql, xKaikakeSimeNengetubi, False)
	Case SQL_NG
		Call asOutputLogTxt("afIsKaikakeSimeZumi", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

    '指定納品日 <= 買掛締年月日
    If afGetNouhinbi <= xKaikakeSimeNengetubi Then

        If Right(xKaikakeSimeNengetubi,2) = "99" Then
            '末尾が99の場合は末日に置き換える
            xKaikakeSimeNengetubi = Left(xKaikakeSimeNengetubi,8) & "末日"
        End If

        'エラー画面に遷移
        Call asTransition_ErrorScreen(P_CON_MSG_KAIKAKESIMEZUMI & "&KaikakeSimeDate=" & xKaikakeSimeNengetubi)

	    afIsKaikakeSimeZumi = True
        Exit Function
    End If

	afIsKaikakeSimeZumi = False

End Function

'************************************************************************
'*	関数名	  : afInsertWorkTable
'*	機能概要  : ワークテーブル登録
'*	引数	  : 無し
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertWorkTable()
	Dim xSql
    Dim xTempNouhinbi
	Dim xTempCount
    Dim xSql_OrderBy

    xTempNouhinbi = afGetNouhinbi

    xSql_OrderBy = ""
    Select Case CLng(Request("rdoSort"))
    Case P_CON_SORT_ORDERBOOK
        xSql_OrderBy = xSql_OrderBy & "    ISNULL(M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.大分類CD "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.中分類CD "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.業者食材CD  "
    Case P_CON_SORT_YUSEN_DAIBUNRUI_SHOKUZAI
        xSql_OrderBy = ""
        xSql_OrderBy = xSql_OrderBy & "    ISNULL(M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.大分類CD "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.業者食材CD  "
    Case P_CON_SORT_SHOKUZAICODE
        xSql_OrderBy = xSql_OrderBy & "    VM_店舗使用食材一覧.業者食材CD "
    Case P_CON_SORT_SHOKUZAIMEISHOU
        xSql_OrderBy = xSql_OrderBy & "    VM_店舗使用食材一覧.業者食材名称 "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.規格  "
        xSql_OrderBy = xSql_OrderBy & "    , VM_店舗使用食材一覧.業者食材CD  "
    End Select

    xSql = ""
    xSql = xSql & "INSERT INTO WJ_受注一括入力 "
    xSql = xSql & "SELECT "
    xSql = xSql & "      '" & Session.SessionID & "'" & "        AS SESSIONID "
    xSql = xSql & "    , '" & Request("hidSearchStartTime") & "' AS 作成日時 "
    xSql = xSql & "    , " & Session("WK_ComCD") & "             AS 仕入先CD "
    xSql = xSql & "    , " & afGetEigyoushoCode & "              AS 仕入先営業所CD "
    xSql = xSql & "    , " & Request("selKigyou") & "            AS 企業CD "
    xSql = xSql & "    , " & Request("selTenpo") & "             AS 店舗CD "
    xSql = xSql & "    , " & Request("selBumon") & "             AS 部門CD "
    xSql = xSql & "    , " & Request("selKamoku") & "            AS 科目CD "
    xSql = xSql & "    , '" & xTempNouhinbi & "'                 AS 納品日 "
    xSql = xSql & "    , VM_店舗使用食材一覧.業者食材CD "
    xSql = xSql & "    , CASE VM_店舗使用食材一覧.規格  "
    xSql = xSql & "        WHEN '' THEN VM_店舗使用食材一覧.業者食材名称  "
    xSql = xSql & "        ELSE VM_店舗使用食材一覧.業者食材名称 + '【' + VM_店舗使用食材一覧.規格 + '】'  "
    xSql = xSql & "        END                                   AS 食材名称 "
    xSql = xSql & "    , 0                                       AS 出荷数量 "
    xSql = xSql & "    , ISNULL(TEMP_受注済量.受注済量,0)        AS 受注済量"
    xSql = xSql & "    , M_単位_出荷単位用.単位名称              AS 出荷単位名称 "
    xSql = xSql & "    , VM_店舗使用食材一覧.発注入数            AS 入数 "
    xSql = xSql & "    , M_単位_受注単位用.単位名称              AS 受注単位名称 "
    xSql = xSql & "    , VM_店舗使用食材一覧.企業食材CD "
    xSql = xSql & "    , ROW_NUMBER() OVER(ORDER BY " & xSql_OrderBy & ") AS 表示順  "
    xSql = xSql & "FROM "
    xSql = xSql & "    VM_店舗使用食材一覧  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              S_入出荷予定伝票MF.業者食材CD "
    xSql = xSql & "            , SUM(  "
    xSql = xSql & "                CASE S_入出荷予定伝票HF.伝票区分  "
    xSql = xSql & "                    WHEN 1 THEN - 1 * S_入出荷予定伝票MF.出荷数量  "
    xSql = xSql & "                    ELSE S_入出荷予定伝票MF.出荷数量  "
    xSql = xSql & "                    END "
    xSql = xSql & "            ) AS 受注済量  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            S_入出荷予定伝票HF  "
    If Request("selKamoku") = "0" Then
        '科目選択無し時
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              S_入出荷予定伝票MF.企業CD "
        xSql = xSql & "            , S_入出荷予定伝票MF.企業伝票番号 "
        xSql = xSql & "            , S_入出荷予定伝票MF.業者食材CD "
        xSql = xSql & "            , S_入出荷予定伝票MF.出荷数量 "
        xSql = xSql & "            , M_大分類.科目CD  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            S_入出荷予定伝票MF  "
        xSql = xSql & "            LEFT JOIN M_企業食材  "
        xSql = xSql & "                ON M_企業食材.企業CD = S_入出荷予定伝票MF.企業CD  "
        xSql = xSql & "                AND M_企業食材.企業食材CD = S_入出荷予定伝票MF.企業食材CD  "
        xSql = xSql & "            LEFT JOIN M_大分類  "
        xSql = xSql & "                ON M_大分類.企業CD = S_入出荷予定伝票MF.企業CD  "
        xSql = xSql & "                AND M_大分類.大分類CD = M_企業食材.大分類CD "
        xSql = xSql & "    ) AS S_入出荷予定伝票MF  "
    Else
        '科目選択時
        xSql = xSql & "            LEFT JOIN S_入出荷予定伝票MF  "
    End If
    xSql = xSql & "                ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD  "
    xSql = xSql & "                AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号  "
    If Request("selKamoku") = "0" Then
        '科目選択無し時
        xSql = xSql & "                AND S_入出荷予定伝票MF.科目CD = S_入出荷予定伝票HF.科目CD "
    End If
    xSql = xSql & "        WHERE "
    xSql = xSql & "            S_入出荷予定伝票HF.企業CD = " & Request("selKigyou")
    xSql = xSql & "            AND S_入出荷予定伝票HF.店舗CD = " & Request("selTenpo")
    xSql = xSql & "            AND S_入出荷予定伝票HF.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "            AND S_入出荷予定伝票HF.仕入日 = '" & xTempNouhinbi & "'  "
    If Request("selKamoku") = "0" Then
        '科目選択無し時
        xSql = xSql & "            AND S_入出荷予定伝票MF.業者食材CD IS NOT NULL "
    Else
        '科目選択時
        xSql = xSql & "            AND S_入出荷予定伝票HF.科目CD = " & Request("selKamoku")
    End If
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            S_入出荷予定伝票MF.業者食材CD "
    xSql = xSql & "    ) TEMP_受注済量  "
    xSql = xSql & "        ON TEMP_受注済量.業者食材CD = VM_店舗使用食材一覧.業者食材CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS M_単位_出荷単位用  "
    xSql = xSql & "        ON M_単位_出荷単位用.単位CD = VM_店舗使用食材一覧.単価単位  "
    xSql = xSql & "    LEFT JOIN M_単位 AS M_単位_受注単位用  "
    xSql = xSql & "        ON M_単位_受注単位用.単位CD = VM_店舗使用食材一覧.発注単位  "

    Select Case CLng(Request("rdoSort"))
    Case P_CON_SORT_ORDERBOOK,P_CON_SORT_YUSEN_DAIBUNRUI_SHOKUZAI
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            , MIN(M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD) AS 発注分類CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.優先順位  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 = (  "
        xSql = xSql & "                SELECT "
        xSql = xSql & "                      MIN(優先順位)  "
        xSql = xSql & "                FROM "
        xSql = xSql & "                    M_ｵｰﾀﾞﾌﾞｯｸ AS TEMP_優先順位  "
        xSql = xSql & "                WHERE "
        xSql = xSql & "                    TEMP_優先順位.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD  "
        xSql = xSql & "                    AND TEMP_優先順位.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD  "
        xSql = xSql & "                    AND TEMP_優先順位.食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            )  "
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            , M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        xSql = xSql & "    ) AS M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = VM_店舗使用食材一覧.企業CD  "
        xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = VM_店舗使用食材一覧.店舗CD  "
        xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = VM_店舗使用食材一覧.企業食材CD  "
        xSql = xSql & "    LEFT JOIN M_店舗  "
        xSql = xSql & "        ON M_店舗.企業CD = VM_店舗使用食材一覧.企業CD  "
        xSql = xSql & "        AND M_店舗.店舗CD = VM_店舗使用食材一覧.店舗CD  "
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            , MIN(M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD) AS 発注分類CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 = (  "
        xSql = xSql & "                SELECT "
        xSql = xSql & "                      MIN(優先順位)  "
        xSql = xSql & "                FROM "
        xSql = xSql & "                    M_業態ｵｰﾀﾞﾌﾞｯｸ AS TEMP_優先順位  "
        xSql = xSql & "                WHERE "
        xSql = xSql & "                    TEMP_優先順位.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD  "
        xSql = xSql & "                    AND TEMP_優先順位.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD  "
        xSql = xSql & "                    AND TEMP_優先順位.食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            )  "
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "            , M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        xSql = xSql & "    ) AS M_業態ｵｰﾀﾞﾌﾞｯｸ  "
        xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = VM_店舗使用食材一覧.企業CD  "
        xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD  "
        xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = VM_店舗使用食材一覧.企業食材CD  "
    End Select

    xSql = xSql & "WHERE "
    xSql = xSql & "    VM_店舗使用食材一覧.仕入先CD = " & Session("WK_ComCD")
    xSql = xSql & "    AND VM_店舗使用食材一覧.企業CD = " & Request("selKigyou")
    xSql = xSql & "    AND VM_店舗使用食材一覧.店舗CD = " & Request("selTenpo")
    xSql = xSql & "    AND VM_店舗使用食材一覧.開始日 <= '" & xTempNouhinbi & "'"
    xSql = xSql & "    AND VM_店舗使用食材一覧.終了日 > '" & xTempNouhinbi & "'"
    xSql = xSql & "    AND VM_店舗使用食材一覧.取扱開始日 <= '" & xTempNouhinbi & "'"
    xSql = xSql & "    AND VM_店舗使用食材一覧.取扱終了日 >= '" & xTempNouhinbi & "'"

    If Request("selHattyuBunrui") <> "0" Then
        '発注分類選択時
        If Request("hidHattyuuBunruiKubun") = "1" Then
            '業態発注分類選択時
            xSql = xSql & "    AND EXISTS(  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & Request("selKigyou")
            xSql = xSql & "            AND EXISTS(  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      *  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    M_店舗  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    M_店舗.企業CD = " & Request("selKigyou")
            xSql = xSql & "                    AND M_店舗.店舗CD = " & Request("selTenpo")
            xSql = xSql & "                    AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
            xSql = xSql & "            )  "
            xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Request("selHattyuBunrui")
            xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = VM_店舗使用食材一覧.企業食材CD "
            xSql = xSql & "    ) "
        Else
            '店舗発注分類選択時
            xSql = xSql & "    AND EXISTS(  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & Request("selKigyou")
            xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = " & Request("selTenpo")
            xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Request("selHattyuBunrui")
            xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = VM_店舗使用食材一覧.企業食材CD "
            xSql = xSql & "    ) "
        End If
    End If

    If Request("selDaibunrui") <> "0" Then
        '大分類選択時
        xSql = xSql & "    AND VM_店舗使用食材一覧.大分類CD = " & Request("selDaibunrui")
    End If

    If Request("txtFromCd") <> "" Then
        '食材コードFrom入力時
        xSql = xSql & "    AND VM_店舗使用食材一覧.業者食材CD >= '" & Request("txtFromCd") & "'  "
    End If

    If Request("txtToCd") <> "" Then
        '食材コードTo入力時
        xSql = xSql & "    AND VM_店舗使用食材一覧.業者食材CD <= '" & Request("txtToCd") & "'  "
    End If

    If Request("txtSyokuzaiNm") <> "" Then
        '食材名称入力時
        xSql = xSql & "    AND VM_店舗使用食材一覧.業者食材名称 LIKE '%" & Request("txtSyokuzaiNm") & "%'  "
    End If

    If Request("selHaisouPattern") <> "-1" Then
        '配送パターン選択時
        xSql = xSql & "    AND VM_店舗使用食材一覧.配送ﾊﾟﾀｰﾝCD = " & Request("selHaisouPattern")
    End If

    '受注済検索押下時
    If Request("hidSearchKubun") = "1" Then
         xSql = xSql & "    AND TEMP_受注済量.業者食材CD IS NOT NULL "
    End If

    'ORDER BY句
    xSql = xSql & " ORDER BY " & xSql_OrderBy

    'DB更新ログ出力
    Call asPutActionLog("検索",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertWorkTable","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertWorkTable = True

End Function

'************************************************************************
'*	関数名	  : afUpdateWorkTable
'*	機能概要  : ワークテーブル更新
'*	引数	  : 無し
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afUpdateWorkTable()
	Dim xSql
	Dim xIdx

    '明細部表示食材分ループ
    For xIdx = 0 To CLng(Request("hidMeisaiDataCount"))
        If Request("hidUpdateFlag" & xIdx) = "True" Then
            '出荷数量の更新があった場合のみUpdateを実行
            xSql = ""
            xSql = xSql & "UPDATE WJ_受注一括入力  "
            xSql = xSql & "SET "
            xSql = xSql & "    出荷数量 = " & CCur(Request("hidSyukkaSuuryou" & xIdx))
            xSql = xSql & "WHERE "
            xSql = xSql & "    SESSIONID = '" & Session.SessionID & "'  "
            xSql = xSql & "    AND 作成日時 = '" & Request("hidSearchStartTime") & "'  "
            xSql = xSql & "    AND 仕入先CD = " & Session("WK_ComCD")
            xSql = xSql & "    AND 仕入先営業所CD = " & afGetEigyoushoCode
            xSql = xSql & "    AND 企業CD = " & Request("selKigyou")
            xSql = xSql & "    AND 店舗CD = " & Request("selTenpo")
            xSql = xSql & "    AND 部門CD = " & Request("selBumon")
            xSql = xSql & "    AND 科目CD = " & Request("selKamoku")
            xSql = xSql & "    AND 納品日 = '" & afGetNouhinbi & "'  "
            xSql = xSql & "    AND 業者食材CD = '" & Request("hidGyoushaShokuzaiCode" & xIdx) & "' "

            'DB更新ログ出力
            Call asPutActionLog("ページ遷移",xSql)

	        'SQL実行
	        If Not cfExecSql(xSql) Then
	            Call asOutputLogTxt("afUpdateWorkTable","meisai.asp",xSql,"")
                Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		        Exit Function
	        End If
        End If
    Next

	afUpdateWorkTable = True

End Function

'************************************************************************
'*	関数名	  : afGetMeisaiFromWorkTable
'*	機能概要  : ワークテーブルからデータ取得
'*	引数	  : rMeisaiData():データ格納用配列
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetMeisaiFromWorkTable(ByRef rButtonDisplayDivision,ByRef rSearchStartRecordNumber,ByRef rMeisaiDataCount,ByRef rMeisaiData())
	Dim xSql

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      食材名称 "
    xSql = xSql & "    , 出荷数量 "
    xSql = xSql & "    , REPLACE(CONVERT(varchar, CONVERT(MONEY, 受注済量), 1), '.00', '') AS 受注済量"
    xSql = xSql & "    , 出荷単位名称 "
    xSql = xSql & "    , 入数 "
    xSql = xSql & "    , 受注単位名称 "
    xSql = xSql & "    , 業者食材CD "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = '" & Session.SessionID & "'  "
    xSql = xSql & "    AND 作成日時 = '" & Request("hidSearchStartTime") & "'  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    表示順 "

    '並び替え処理

	'SQL実行
    rButtonDisplayDivision = cfMkSearchTbl(xSql,CLng(Request("hidPageHoukou")),CLng(Request("selKensu")),rSearchStartRecordNumber,rMeisaiDataCount, rMeisaiData, False)
	Select Case rButtonDisplayDivision
	Case SQL_DATA_NONE
        Call asTransition_ErrorScreen(P_CON_MSG_NODATA)
		Exit Function
	Case SQL_NG
		Call asOutputLogTxt("afGetMeisaiFromWorkTable", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

	afGetMeisaiFromWorkTable = True

End Function

'************************************************************************
'*	関数名	  : asCreateHtml
'*	機能概要  : HTML生成
'*	引数	  : vMeisaiData():データ格納用配列
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'*            : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Sub asCreateHtml(ByVal vButtonDisplayDivision,ByVal vSearchStartRecordNumber,ByVal vMeisaiDataCount,ByVal vMeisaiData())
Dim xButtonNext
Dim xButtonBack
Dim xIdx
Dim xShukkaSuuryou
Dim xCurrentPage

	'改ページボタン表示判別
	select case vButtonDisplayDivision
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' id='idBtnNext' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' id='idBtnBack' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' id='idBtnBack' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px'>"
		xButtonNext="<input type='button' value='次のデータ' id='idBtnNext' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px'>"
	end select

    xCurrentPage = CLng(vSearchStartRecordNumber)/CLng(Request("selKensu"))+1
%>
<html>

<%Call asCreateHtml_Head %>
<body>
	<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
        <!--ページ遷移用div(スクロールしない)-->
        <div id="Layer_Top" style="position:absolute; width:98%; height:25px; z-index:2;top: 0px;left:0px;">

        <!--ページ遷移用テーブル-->
       	<table WIDTH="690" ALIGN="left" height="28px" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gj.gif"  id="tablePageMove">
            <tr height="28px" valign="bottom">
                <!--前のデータボタン-->
                <td width="23%" align="right"><%=xButtonBack%></td>

                <!--ページ遷移セレクトボックス-->
		        <td NOWRAP align="center" width="45%">
			        <table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			            <tr>
                            <td NOWRAP bgcolor="<% = REFER_TABLE_TITLE %>" height="21px" align="center">
				            <font color="white">件数：</font>
				            <font color="white"><strong><% = vMeisaiDataCount %></strong></font>
				            <font color="white">件（</font>
				            <select id="idSelPage" name="selPage" style="WIDTH: 45px">
				            <%For xIdx=1 To (CLng(vMeisaiDataCount)+CLng(Request("selKensu"))-1)\CLng(Request("selKensu"))
					            If xIdx = xCurrentPage Then
						            %><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					            Else
						            %><option value="<%=xIdx%>"><%=xIdx%></option><%
					            End if
				            next%>
                            </select>
				            <font color="white"> / <% = (CLng(vMeisaiDataCount)+CLng(Request("selKensu"))-1)\CLng(Request("selKensu")) %>ページ）
				            </font>
                            </td>
                        </tr>
			        </table>
                </td>

                <!--次のデータボタン-->
		        <td width="16%" align="left"><%=xButtonNext%>
                </td>
                <!--更新ボタン-->
                <td width="16%" align="right">
                    <input type='button' value='更新' id='idBtnUpdate' name='BtnUpdate' style='HEIGHT: 23px; WIDTH: 80px ;background-color:rgb(255, 102, 255);color:White'>
                </td>
            </tr>
            <tr><td colspan="4">
	    <table width="690" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" 
	     bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>" align="left" id="tableHaeder">
		    <colgroup>
			    <col width="196px" />
			    <col width="95px" />
			    <col width="70px" />
			    <col width="47px" />
			    <col width="35px" />
			    <col width="95px" />
			    <col width="47px" />
			    <col width="95px" />
		    </colgroup>
	        <tr bgcolor="<% = REFER_TABLE_TITLE %>">
		        <td nowrap align=center><font color="white">食材名&nbsp;【規格】</font></td>
		        <td nowrap align=center><font color="white">出荷数量</font></td>
		        <td nowrap align=center><font color="white">受注済量</font></td>
		        <td nowrap align=center><font color="white">出荷<br />単位</font></td>
		        <td nowrap align=center><font color="white">入数</font></td>
		        <td nowrap align=center><font color="white">受注数量</font></td>
		        <td nowrap align=center><font color="white">受注<br />単位</font></td>
		        <td nowrap align=center><font color="white">食材コード</font></td>
            </tr>
        </table>
        </td></tr>
        </table>
        </div>

       <!--明細用div-->
       <div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:0px;">
       <table BORDER="0"><TR height="60px"><td></td></tr></table>
	   <table width="690" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" 
	     bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>" align="left">
		    <colgroup>
			    <col width="196px" />
			    <col width="95px" />
			    <col width="70px" />
			    <col width="47px" />
			    <col width="35px" />
			    <col width="95px" />
			    <col width="47px" />
			    <col width="95px" />
		    </colgroup>
<%
        '取得件数分ループ
        For xIdx = 0 to Ubound(vMeisaiData,2)
            
            '初期化
            If afIsShukkaTanni Then
                xShukkaSuuryou = ""
            Else
                xShukkaSuuryou = 0
            End If

            'ページ遷移かつ出荷数量が0以外の場合は出荷数量をセット
            If Not afIsSearch Then
                If vMeisaiData(1,xIdx) <> 0 Then
                    xShukkaSuuryou = vMeisaiData(1,xIdx)
                End If
            End If
%>
	        <tr height="25px">
                <!--食材名 【規格】-->
		        <td align="left" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <%=vMeisaiData(0,xIdx)%>
		        </td>
                <!--出荷数量-->
		        <td align="right" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
<%                  If afIsShukkaTanni Then%>
			            <input type="text" class='SyukkaSuuryou' id="idTxtSyukkaSuuryou<%=xIdx%>" name="txtSyukkaSuuryou<%=xIdx%>" maxlength="13" style="width:100%; height:21px; text-align:right; ime-mode:disabled;" value="<%=xShukkaSuuryou%>">
<%                  Else%>
                        <span id="idSpanShukkaSuuryou<%=xIdx%>"><%=xShukkaSuuryou%></span>
<%                  End If%>
		        </td>
                <!--受注済量-->
		        <td align="right" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <%=vMeisaiData(2,xIdx)%>
		        </td>
                <!--出荷単位-->
		        <td align="center" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <%=vMeisaiData(3,xIdx)%>
		        </td>
                <!--入数-->
		        <td align="right" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <span id="idSpanIrisuu<%=xIdx%>"><%=vMeisaiData(4,xIdx)%></span>
		        </td>
                <!--受注数量-->
		        <td align="right" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
<%                  If afIsShukkaTanni Then%>
                        <span id="idSpanJutyuSuuryou<%=xIdx%>">0</span>
<%                  Else%>
    			        <input type="text" class='JutyuSuuryou' id="idTxtJutyuSuuryou<%=xIdx%>" name="txtJutyuSuuryou<%=xIdx%>" maxlength="13" style="width:100%; height:21px; text-align:right; ime-mode:disabled;">
<%                  End If%>
		        </td>
                <!--受注単位-->
		        <td align="center" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <%=vMeisaiData(5,xIdx)%>
		        </td>
                <!--食材コード-->
		        <td align="right" bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			        <%=vMeisaiData(6,xIdx)%>
		        </td>

                <!--ワーク更新時ループ用隠し項目-->
                <input type="hidden" class="hidSyukkaSuuryou" id="hidSyukkaSuuryou<%=xIdx%>" name="hidSyukkaSuuryou<%=xIdx%>" value='<%=xShukkaSuuryou%>'>
                <input type="hidden" id="hidUpdateFlag<%=xIdx%>" name="hidUpdateFlag<%=xIdx%>">
                <input type="hidden" id="hidGyoushaShokuzaiCode<%=xIdx%>" name="hidGyoushaShokuzaiCode<%=xIdx%>" value='<%=vMeisaiData(6,xIdx)%>'>
            </tr>
<%
	    Next
%>
        </table>
        </div>

        <!--ページ遷移時に使う項目をhiddenで保持-->
        <!--検索開始時間-->
        <input type="hidden" name="hidSearchStartTime" value='<%=Request("hidSearchStartTime")%>'/>
        <!--検索条件-->
        <input type="hidden" name="selEigyousho" value='<%=Request("selEigyousho")%>'>
        <input type="hidden" name="selKigyou" value='<%=Request("selKigyou")%>'>
        <input type="hidden" name="selTenpo" value='<%=Request("selTenpo")%>'>
        <input type="hidden" name="selBumon" value='<%=Request("selBumon")%>'>
        <input type="hidden" name="selKamoku" value='<%=Request("selKamoku")%>'>
        <input type="hidden" name="selYear" value='<%=Request("selYear")%>'>
        <input type="hidden" name="selMonth" value='<%=Request("selMonth")%>'>
        <input type="hidden" name="selDay" value='<%=Request("selDay")%>'>
        <input type="hidden" name="rdoSuuryouTanni" value='<%=Request("rdoSuuryouTanni")%>'>
        <input type="hidden" name="selKensu" value='<%=Request("selKensu")%>'>
        <input type="hidden" name="selHattyuBunrui" value='<%=Request("selHattyuBunrui")%>'>
        <input type="hidden" name="hidHattyuuBunruiKubun" value='<%=Request("hidHattyuuBunruiKubun")%>'>
        <input type="hidden" name="selDaibunrui" value='<%=Request("selDaibunrui")%>'>
        <input type="hidden" name="txtFromCd" value='<%=Request("txtFromCd")%>'>
        <input type="hidden" name="txtToCd" value='<%=Request("txtToCd")%>'>
        <input type="hidden" name="txtSyokuzaiNm" value='<%=Request("txtSyokuzaiNm")%>'>
        <input type="hidden" name="selHaisouPattern" value='<%=Request("selHaisouPattern")%>'>
        <input type="hidden" name="rdoSort" value='<%=Request("rdoSort")%>'>
        <!--ページ遷移用-->
        <input type="hidden" name="hidPageHoukou">
        <input type="hidden" name="hidSearchStartRecordNumber" value='<%=vSearchStartRecordNumber%>'>
        <input type="hidden" name="hidSelPage" value='<%=xCurrentPage%>'>
        <!--ワーク更新時ループ用-->
        <input type="hidden" name="hidMeisaiDataCount" value='<%=Ubound(vMeisaiData,2)%>'>
        <!--更新ボタン押下時用-->
        <input type="hidden" name="hidUpdateFlag">
        <!--金額チェック用-->
        <input type="hidden" id="dummyForKingakuCheck">
        <div id="divForKingakuCheck"></div>

    </form>
</body>
<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
<script type="text/javascript" src="../../../food/common_t/js_common.js?Rev=<%= COMMON_T_JS_REVISION %>"></script>
<%cfChgNumToStr%>  <!--数値をカンマ編集する-->
<script type="text/javascript">
var jForcusIdx  //フォーカス用インデックス
var jKingakuCheckFlag //金額チェック中フラグ
function asjOffSetTable() {
    var LeftWidth
    LeftWidth = (document.body.clientWidth - 700) / 2;

    $("#tablePageMove").offset({ top: 0, left: LeftWidth });
    $("#tableHaeder").offset({ top: 29, left: LeftWidth });
    $("#Layer_Bottom").offset({ top: 0, left:LeftWidth });
    $("#Layer_Bottom").width(document.body.clientWidth-LeftWidth);
}
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {
        
        //テーブル位置を調整
        asjOffSetTable();

        var timer = false;
        $(window).resize(function() {
            if (timer !== false) {
                clearTimeout(timer);
            }
            timer = setTimeout(function() {
                asjOffSetTable();
            }, 200);
        });

        //------------------------------------------------
        // 次のデータ押下時処理
        //------------------------------------------------
        $("#idBtnNext").click(function () {
            ajDisable(true);
            if (jKingakuCheckFlag) {
				// 金額チェック中の場合は少し待ってから再実行
				setTimeout(function () {$("#idBtnNext").trigger('click');}, 200);
            } else {
				if (ChkKoushin()) {
				    frmKoushin.hidPageHoukou.value = 1;
				    frmKoushin.selPage.value++;
				    frmKoushin.action="meisai.asp";
				    frmKoushin.submit();
				} else {
				    asjSetForcus();
				    ajDisable(false);
				}
			}
        });

        //------------------------------------------------
        // 前のデータ押下時処理
        //------------------------------------------------
        $("#idBtnBack").click(function () {
            ajDisable(true);
            if (jKingakuCheckFlag) {
				// 金額チェック中の場合は少し待ってから再実行
				setTimeout(function () {$("#idBtnBack").trigger('click');}, 200);
            } else {
				if (ChkKoushin()) {
				    frmKoushin.hidPageHoukou.value = 2;
				    frmKoushin.selPage.value--;
				    frmKoushin.action="meisai.asp";
				    frmKoushin.submit();
				} else {
				    asjSetForcus();
				    ajDisable(false);
				}
			}
        });

        //------------------------------------------------
        // ページセレクトボックス変更時処理
        //------------------------------------------------
        $("#idSelPage").change(function () {
            ajDisable(true);
            if (jKingakuCheckFlag) {
				// 金額チェック中の場合は少し待ってから再実行
				setTimeout(function () {$("#idSelPage").trigger('change');}, 200);
            } else {
            	if (ChkKoushin()) {
				    frmKoushin.selPage.value = this.value;
				    MovePage(frmKoushin.selPage.value);
				} else {
				    frmKoushin.selPage.value = frmKoushin.hidSelPage.value;
				    asjSetForcus();
				    ajDisable(false);
				}
			}
        });

        //------------------------------------------------
        // 出荷数量変更時
        //------------------------------------------------
        $(".SyukkaSuuryou").change(function () {
            var jMeisaiIndex;
            jMeisaiIndex = $(this).attr('name').substring('txtSyukkaSuuryou'.length);

            //隠し項目更新
            UpdateHidden(jMeisaiIndex);

            //金額チェック
            csjCheckKingaku(jMeisaiIndex);

            //受注数量表示
             asjDisplayJutyuSuuryou($(this));
        });

        //------------------------------------------------
        // 出荷数量キーアップ時
        //------------------------------------------------
        $(".SyukkaSuuryou").keyup(function () {
            var jMeisaiIndex;
            jMeisaiIndex = $(this).attr('name').substring('txtSyukkaSuuryou'.length);

            //Enterで次の食材に移動
            if(window.event.keyCode==13){
                var jFocusTarget
                jFocusTarget = parseInt(jMeisaiIndex) + 1;
                if (jFocusTarget == <%=Request("selKensu")%>) {
                    jFocusTarget = 0;
                }
                $("#idTxtSyukkaSuuryou"+jFocusTarget).focus();
            }
        });

        //------------------------------------------------
        // 受注数量キーアップ時
        //------------------------------------------------
        $(".JutyuSuuryou").keyup(function () {
            var jMeisaiIndex;
            jMeisaiIndex = $(this).attr('name').substring('txtJutyuSuuryou'.length);

            //Enterで次の食材に移動
            if(window.event.keyCode==13){
                var jFocusTarget
                jFocusTarget = parseInt(jMeisaiIndex) + 1;
                if (jFocusTarget == <%=Request("selKensu")%>) {
                    jFocusTarget = 0;
                }
                $("#idTxtJutyuSuuryou"+jFocusTarget).focus();
            }
        });

        //------------------------------------------------
        // 受注数量変更時
        //------------------------------------------------
        $(".JutyuSuuryou").change(function () {
            var jMeisaiIndex;
            jMeisaiIndex = $(this).attr('name').substring('txtJutyuSuuryou'.length);

            //出荷数量表示
             asjDisplayShukkaSuuryou($(this));

            //隠し項目更新
            UpdateHidden(jMeisaiIndex);

            //金額チェック
            csjCheckKingaku(jMeisaiIndex);
        });

        //------------------------------------------------
        // 出荷数量に数値が入っていたら受注数量を表示
        //------------------------------------------------
        $(".hidSyukkaSuuryou").each(function(){

            if ($(this).val() == 0){
                return;
            }
            //受注数量表示
            asjDisplayJutyuSuuryou($(this));

        });

        //------------------------------------------------
        // 更新ボタン押下時処理
        //------------------------------------------------
        $("#idBtnUpdate").click(function () {
            if (jKingakuCheckFlag) {
				// 金額チェック中の場合は少し待ってから再実行
				setTimeout(function () {$("#idBtnUpdate").trigger('click');}, 200);
            } else {
				parent.fraCommand.asjKousin();
			}
        });
    })

//受注数量表示
function asjDisplayJutyuSuuryou(jHidSyukkaSuuryou) {
    var jMeisaiIndex;
    jMeisaiIndex = jHidSyukkaSuuryou.attr('name').substring('hidSyukkaSuuryou'.length);
<% If afIsShukkaTanni Then%>
    //数値でないものを空白、数値はカンマ編集
    $("#idSpanJutyuSuuryou" + jMeisaiIndex).text(csFormat(csjCalcJutyuSuuryou(jMeisaiIndex)));
<% Else%>
    $("#idTxtJutyuSuuryou" + jMeisaiIndex).val(csjCalcJutyuSuuryou(jMeisaiIndex));
<% End If%>

}

//受注数量計算
function csjCalcJutyuSuuryou(jMeisaiIndex) {
    var jShukkaSuu  //出荷数量
    var jIrisuu     //入数
    var jJutyuSuu   //受注数量

    jShukkaSuu = $("#hidSyukkaSuuryou" + jMeisaiIndex).val();
    jIrisuu = $("#idSpanIrisuu" + jMeisaiIndex).text();

    //受注数量 = 出荷数量÷入数
    jJutyuSuu = jShukkaSuu / jIrisuu;

    //小数点第2位を四捨五入
    jJutyuSuu = csjRound(jJutyuSuu,1);

    return jJutyuSuu;
}

//出荷数量表示
function asjDisplayShukkaSuuryou(jTxtJutyuSuuryou) {
    var jMeisaiIndex;
    jMeisaiIndex = jTxtJutyuSuuryou.attr('name').substring('txtJutyuSuuryou'.length);
    $("#idSpanShukkaSuuryou" + jMeisaiIndex).text(csjCalcShukkaSuuryou(jMeisaiIndex));
}

//出荷数量計算
function csjCalcShukkaSuuryou(jMeisaiIndex) {
    var jShukkaSuu  //出荷数量
    var jIrisuu     //入数
    var jJutyuSuu   //受注数量

    jJutyuSuu = $("#idTxtJutyuSuuryou" + jMeisaiIndex).val();
    jIrisuu = $("#idSpanIrisuu" + jMeisaiIndex).text();

    //受注数量 = 受注数量 × 入数
    jShukkaSuu = jJutyuSuu * jIrisuu;

    //小数点第4位を四捨五入
    jShukkaSuu = csjRound(jShukkaSuu,3);

    return jShukkaSuu;
}

//数値でないものを空白、数値はカンマ編集
function csFormat(jNumber) {
    if (isNaN(jNumber)) {
        jNumber = '';
    } else {
        jNumber = cfChgNumToStr(jNumber);
    }
    return jNumber;
}

//引数の桁に四捨五入する
//(例) csjRound(0.25,1) → 0.3
function csjRound(jNumber,jRoundDecimalPoint) {
    var jTempNumber;

    jTempNumber = jNumber * Math.pow(10,jRoundDecimalPoint);
    if (jNumber < 0) {
        //マイナスの場合は絶対値を四捨五入
        jTempNumber = jTempNumber * -1;
    }
    jTempNumber = Math.round(jTempNumber);
    jTempNumber = jTempNumber / Math.pow(10,jRoundDecimalPoint);
    if (jNumber < 0) {
        //マイナスの場合は絶対値を四捨五入
        jTempNumber = jTempNumber * -1;
    }
    return jTempNumber;
}

//隠し項目更新
function UpdateHidden(jMeisaiIndex) {

<% If afIsShukkaTanni Then%>
    //出荷数量
    $("#hidSyukkaSuuryou"+jMeisaiIndex).val($("#idTxtSyukkaSuuryou"+jMeisaiIndex).val());
<% Else%>
    //出荷数量
    $("#hidSyukkaSuuryou"+jMeisaiIndex).val($("#idSpanShukkaSuuryou"+jMeisaiIndex).text());
    //数値でないものを空白、数値はカンマ編集
    $("#idSpanShukkaSuuryou"+jMeisaiIndex).text(csFormat($("#idSpanShukkaSuuryou"+jMeisaiIndex).text()));
<% End If%>

    if ($("#hidSyukkaSuuryou"+jMeisaiIndex).val() == '') {
        $("#hidSyukkaSuuryou"+jMeisaiIndex).val(0);
    };

    //更新フラグ
    $("#hidUpdateFlag"+jMeisaiIndex).val('True');
}

//指定ページへ移動
function MovePage(xNum)
{
	ajDisable(true);
	frmKoushin.action="meisai.asp";
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidSearchStartRecordNumber.value=<%=Request("selKensu")%> * (xNum - 2);
	frmKoushin.submit();
}

function ajDisable(bMode)
{
<%	Select Case vButtonDisplayDivision %>
<%		Case BUTTON_NEXT %>
			document.frmKoushin.btnNext.disabled = bMode;
<%		Case BUTTON_BACK %>
			document.frmKoushin.btnBack.disabled = bMode;
<%		Case BUTTON_BOTH %>
			document.frmKoushin.btnNext.disabled = bMode;
			document.frmKoushin.btnBack.disabled = bMode;
<%	End Select %>

	document.frmKoushin.selPage.disabled = bMode;
	document.frmKoushin.BtnUpdate.disabled = bMode;
	parent.fraCommand.imgKensaku.disabled = bMode;
	parent.fraCommand.imgKoushin.disabled = bMode;
	if(bMode == true) {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgJutyuzumiKensaku.src="../images/jutyuzumi_disable.png";
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	} else {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		parent.fraCommand.imgJutyuzumiKensaku.src="../images/jutyuzumi.png";
		parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	}
}

//更新前チェック
function ChkKoushin()
{	
	var idx;

    //金額チェック中の場合は抜ける
    if (jKingakuCheckFlag) {
        return false;
    }

	for (idx = 0; idx <= <% = ubound(vMeisaiData,2) %>; idx++){
        jForcusIdx = null;
        <% If afIsShukkaTanni Then%>
            //数値チェック
            if (!csjIsNumber(parent.fraList.document.frmKoushin.elements['txtSyukkaSuuryou'+idx])) {
                return false;
            }

		    <% csIsNumeric2 "parent.fraList.document.frmKoushin.elements['txtSyukkaSuuryou'+idx]","7","3" %>
        <% Else%>
            //数値チェック
            if (!csjIsNumber(parent.fraList.document.frmKoushin.elements['txtJutyuSuuryou'+idx])) {
                return false;
            }

		    <% csIsNumeric2 "parent.fraList.document.frmKoushin.elements['txtJutyuSuuryou'+idx]","7","1" %>
            jForcusIdx = idx;
		    <% csIsNumeric2 "parent.fraList.document.frmKoushin.elements['hidSyukkaSuuryou'+idx]","7","3" %>
        <% End If%>
	}
	return true;
}

//出荷単位で受注数量の桁数チェックに引っかかった場合のセットフォーカス
function asjSetForcus() {
    if (isNaN(jForcusIdx)) {
        return;
    }
    $("#idTxtJutyuSuuryou"+jForcusIdx).focus();
}

//数値チェック
function csjIsNumber(jText) {
    //数値でない場合エラー
    if (isNaN(jText.value)) {
        alert('正しい数値を入力してください');
        jText.focus();
        return false;
    }
    return true;
}

//金額入力チェック
function csjCheckKingaku(jMeisaiIndex) {
var jTextId
var jLabelId

    //数値でない場合は抜ける
    if (isNaN($("#hidSyukkaSuuryou"+jMeisaiIndex).val())) {
        return;
    }

    jKingakuCheckFlag = true;

    <% If afIsShukkaTanni Then%>
        jTextId = 'idTxtSyukkaSuuryou'+jMeisaiIndex;
        jLabelId = 'idSpanJutyuSuuryou'+jMeisaiIndex;
    <% Else%>
        jTextId = 'idTxtJutyuSuuryou'+jMeisaiIndex;
        jLabelId = 'idSpanShukkaSuuryou'+jMeisaiIndex;
    <% End If%>

	// Ajax処理実施
	$("#divForKingakuCheck").load
		("ajax.asp"
		 , { processing           : <%= P_CON_PHASE_CHECK_KINGAKU %>
            ,KigyouCode           : <%=Request("selKigyou")%>
            , TenpoCode           : <%=Request("selTenpo")%>
            , GyoushaShokuzaiCode : String($("#hidGyoushaShokuzaiCode"+jMeisaiIndex).val())
            , Nouhinbi            : '<%=afGetNouhinbi%>'
            , SyukkaSuuryou       : String($("#hidSyukkaSuuryou"+jMeisaiIndex).val())
            , TextId              : jTextId
            , LabelId             : jLabelId
            , UpdateFlag          : 'hidUpdateFlag'+jMeisaiIndex
           }
         , function(text, status) {
	            if (!csjCommonCallBack(text)) {
	　　            return;
	            }
				cfCheckKingaku_CallBack(text, status);
			}
        );
}
// 金額入力チェックコールバック
function cfCheckKingaku_CallBack(text, status) {
    jKingakuCheckFlag = false;
}

//共通コールバック
function csjCommonCallBack(jText) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(jText)) {
	　　return false;
	}
    return true;
}
</script>
</html>
<%
    '待ち画面を閉じる
    Call asClose_WateScreen(True)

End Sub

'************************************************************************
'*	関数名	  : afMakeDenpyou
'*	機能概要  : 伝票作成
'*	引数	  : 無し
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afMakeDenpyou()
Dim xHasuuSetteiData()          '端数設定
Dim xUpdateTargetData()         '更新対象
Dim xDenpyouCount               '伝票件数
Dim xSiireSaishuuDenpyouBangou  '仕入最終伝票番号

    '端数処理設定を取得
    If Not afGetHasuuSettei(xHasuuSetteiData) Then
        Exit Function
    End If

    'ワークテーブルから更新対象データ取得
    If Not afGetUpdateTargetData(xUpdateTargetData,xHasuuSetteiData) Then
        Exit Function
    End If

    'WJ_受注一括入力_伝票MFの登録
    If Not afInsertTempTableMF(xUpdateTargetData,xDenpyouCount) Then
        Exit Function
    End If

    'WJ_受注一括入力_伝票HFの登録
    If Not afInsertTempTableHF(xHasuuSetteiData) Then
        Exit Function
    End If

    'トランザクション開始
    objConn.BeginTrans

    '仕入最終伝票番号を取得
    If Not afGetSiireSaishuuDenpyouBangou(xSiireSaishuuDenpyouBangou) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'M_企業の更新
    If Not afUpdateKigyouMastar(CLng(xSiireSaishuuDenpyouBangou) + xDenpyouCount) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'S_売上伝票MFの登録
    If Not afInsertUriageDenpyouMF(xSiireSaishuuDenpyouBangou) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'S_売上伝票HFの登録
    If Not afInsertUriageDenpyouHF(xSiireSaishuuDenpyouBangou) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'S_入出荷予定伝票MFの登録
    If Not afInsertNyuushukkaDenpyouMF(xSiireSaishuuDenpyouBangou) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'S_入出荷予定伝票HFの登録
    If Not afInsertNyuushukkaDenpyouHF(xSiireSaishuuDenpyouBangou) Then
        objConn.RollbackTrans
        Exit Function
    End If

    'コミット
    objConn.CommitTrans

	afMakeDenpyou = True

End Function

'************************************************************************
'*	関数名	  : afGetHasuuSettei
'*	機能概要  : 端数設定を取得
'*	引数	  : rHasuuSetteiData：端数設定
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetHasuuSettei(ByRef rHasuuSetteiData)
Dim xSql
Dim xTempCount

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_企業仕入先.合計端数桁数 "
    xSql = xSql & "    , M_企業仕入先.合計端数処理区分 "
    xSql = xSql & "    , M_企業仕入先.消費税端数桁数 "
    xSql = xSql & "    , M_企業仕入先.消費税端数処理区分  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_企業仕入先 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_企業仕入先.企業CD = " & Request("selKigyou")
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = " & Session("WK_ComCD")

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCount, rHasuuSetteiData, False)
	Case SQL_DATA_NONE
        Call asTransition_ErrorScreen(P_CON_MSG_KIGYOU_NODATA)
		Exit Function
	Case SQL_DATA_NONE,SQL_NG
		Call asOutputLogTxt("afGetHasuuSettei", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

	afGetHasuuSettei = True

End Function

'************************************************************************
'*	関数名	  : afGetUpdateTargetData
'*	機能概要  : ワークテーブルから更新対象データ取得
'*	引数	  : rUpdateTargetData ：更新対象データ
'*	    	  : vHasuuSetteiData  ：端数設定
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetUpdateTargetData(ByRef rUpdateTargetData(),ByVal vHasuuSetteiData())
Dim xSql
Dim xTempCount

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      WJ_受注一括入力.企業食材CD "
    xSql = xSql & "    , WJ_受注一括入力.業者食材CD "
    xSql = xSql & "    , WJ_受注一括入力.出荷数量 "
    xSql = xSql & "    , VM_店舗使用食材単価一覧.店舗売価 AS 店舗仕入単価 "
    xSql = xSql & "    , DBO.FN_CALCULATEHASUU(  "
    xSql = xSql & "        WJ_受注一括入力.出荷数量 * VM_店舗使用食材単価一覧.店舗売価 "
    xSql = xSql & "        , " & vHasuuSetteiData(0,0)  'M_企業仕入先.合計端数桁数
    xSql = xSql & "        , " & vHasuuSetteiData(1,0)  'M_企業仕入先.合計端数処理区分
    xSql = xSql & "    )                                  AS 店舗仕入金額 "
    xSql = xSql & "    , VM_店舗使用食材単価一覧.本部売価 AS 仕入単価 "
    xSql = xSql & "    , DBO.FN_CALCULATEHASUU(  "
    xSql = xSql & "        WJ_受注一括入力.出荷数量 * VM_店舗使用食材単価一覧.本部売価 "
    xSql = xSql & "        , " & vHasuuSetteiData(0,0)  'M_企業仕入先.合計端数桁数
    xSql = xSql & "        , " & vHasuuSetteiData(1,0)  'M_企業仕入先.合計端数処理区分
    xSql = xSql & "    )                                  AS 仕入金額 "
    xSql = xSql & "    , CASE WJ_受注一括入力.科目CD  "
    xSql = xSql & "        WHEN 0 THEN M_大分類.科目CD  "
    xSql = xSql & "        ELSE WJ_受注一括入力.科目CD  "
    xSql = xSql & "        END                            AS 科目CD "
    xSql = xSql & "    , VM_店舗使用食材単価一覧.消費税区分 "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力  "
    xSql = xSql & "    LEFT JOIN VM_店舗使用食材単価一覧  "
    xSql = xSql & "        ON VM_店舗使用食材単価一覧.企業CD = WJ_受注一括入力.企業CD  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.店舗CD = WJ_受注一括入力.店舗CD  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.仕入先CD = WJ_受注一括入力.仕入先CD  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.業者食材CD = WJ_受注一括入力.業者食材CD  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.開始日 <= WJ_受注一括入力.納品日  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.終了日 > WJ_受注一括入力.納品日  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.取扱開始日 <= WJ_受注一括入力.納品日  "
    xSql = xSql & "        AND VM_店舗使用食材単価一覧.取扱終了日 >= WJ_受注一括入力.納品日  "
    xSql = xSql & "    LEFT JOIN M_大分類  "
    xSql = xSql & "        ON M_大分類.企業CD = WJ_受注一括入力.企業CD  "
    xSql = xSql & "        AND M_大分類.大分類CD = VM_店舗使用食材単価一覧.大分類CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力.SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "    AND WJ_受注一括入力.作成日時 = '" & Request("hidSearchStartTime") & "'"
    xSql = xSql & "    AND WJ_受注一括入力.出荷数量 <>.0  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    科目CD "
    xSql = xSql & "    , WJ_受注一括入力.表示順 "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCount, rUpdateTargetData, False)
	Case SQL_DATA_NONE
        Call asTransition_ErrorScreen(P_CON_MSG_NODATA_FOR_UPDATE)
		Exit Function
	Case SQL_NG
		Call asOutputLogTxt("afGetUpdateTargetData", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

	afGetUpdateTargetData = True

End Function

'************************************************************************
'*	関数名	  : afInsertTempTableMF
'*	機能概要  : Tempテーブル登録(明細)
'*	引数	  : vUpdateTargetData：更新対象データ
'*	    	  : rDenpyouCount    ：伝票件数
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertTempTableMF(ByVal vUpdateTargetData(),ByRef rDenpyouCount)
Dim xIdx
Dim xSql
Dim xTempDenpyouBangou
Dim xTempGyouBangou
Dim xLastKamokuCode

    '初期化
    xTempDenpyouBangou = 0
    xTempGyouBangou = 0
    xLastKamokuCode = 0
    For xIdx = 0 To Ubound(vUpdateTargetData,2)
        
        '伝票番号、行番号を計算
        Call asCalcDenpyouBangou(xTempDenpyouBangou,xTempGyouBangou,xLastKamokuCode,vUpdateTargetData(7,xIdx))
        
        xSql = ""
        xSql = xSql & "INSERT INTO WJ_受注一括入力_伝票MF (  "
        xSql = xSql & "    SESSIONID "
        xSql = xSql & "    , 作成日時 "
        xSql = xSql & "    , 企業CD "
        xSql = xSql & "    , 企業伝票番号 "
        xSql = xSql & "    , 行番号 "
        xSql = xSql & "    , 企業食材CD "
        xSql = xSql & "    , 業者食材CD "
'        xSql = xSql & "    , 発注数量 "
        xSql = xSql & "    , 出荷数量 "
        xSql = xSql & "    , 仕入数量 "
        xSql = xSql & "    , 店舗仕入単価 "
        xSql = xSql & "    , 店舗仕入金額 "
        xSql = xSql & "    , 仕入単価 "
        xSql = xSql & "    , 仕入金額 "
'        xSql = xSql & "    , 摘要CD "
'        xSql = xSql & "    , 摘要文言 "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & "    , 科目CD "
        xSql = xSql & "    , 消費税区分 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "      '" & Session.SessionID & "'"               'SESSIONID
        xSql = xSql & "    , '" & Request("hidSearchStartTime") & "'"   '作成日時
        xSql = xSql & "    , " & Request("selKigyou")                   '企業CD
        xSql = xSql & "    , " & xTempDenpyouBangou                     '企業伝票番号
        xSql = xSql & "    , " & xTempGyouBangou                        '行番号
        xSql = xSql & "    , '" & vUpdateTargetData(0,xIdx) & "'"       '企業食材CD
        xSql = xSql & "    , '" & vUpdateTargetData(1,xIdx) & "'"       '業者食材CD
'        xSql = xSql & "    , " & 12345678                              '発注数量
        xSql = xSql & "    , " & vUpdateTargetData(2,xIdx)              '出荷数量
        xSql = xSql & "    , " & vUpdateTargetData(2,xIdx)              '仕入数量
        xSql = xSql & "    , " & vUpdateTargetData(3,xIdx)              '店舗仕入単価
        xSql = xSql & "    , " & vUpdateTargetData(4,xIdx)              '店舗仕入金額
        xSql = xSql & "    , " & vUpdateTargetData(5,xIdx)              '仕入単価
        xSql = xSql & "    , " & vUpdateTargetData(6,xIdx)              '仕入金額
'        xSql = xSql & "    , " & 12345678                              '摘要CD
'        xSql = xSql & "    , " & 12345678                              '摘要文言
        xSql = xSql & "    , '" & Session("LogonID") & "'"  'ﾕｰｻﾞID
        xSql = xSql & "    , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108)" '更新日付
        xSql = xSql & "    , " & vUpdateTargetData(7,xIdx)              '科目CD
        xSql = xSql & "    , " & vUpdateTargetData(8,xIdx)              '消費税区分
        xSql = xSql & ")  "

        'DB更新ログ出力
        Call asPutActionLog("Tempテーブル登録(明細)",xSql)

	    'SQL実行
	    If Not cfExecSql(xSql) Then
	        Call asOutputLogTxt("afInsertTempTableMF","meisai.asp",xSql,"")
            Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		    Exit Function
	    End If
    Next

    '伝票件数をセット
    rDenpyouCount = xTempDenpyouBangou

	afInsertTempTableMF = True

End Function

'************************************************************************
'*	関数名	  : afCalcDenpyouBangou
'*	機能概要  : 伝票番号、行番号を計算
'*	引数	  : rDenpyouBangou ：伝票番号
'*	    	  : rGyouBangou    ：行番号
'*	    	  : rLastKamokuCode：前回科目コード
'*	    	  : vNewKamokuCode ：新科目コード
'*	戻り値    : 計算結果
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asCalcDenpyouBangou(ByRef rDenpyouBangou,ByRef rGyouBangou,ByRef rLastKamokuCode,ByVal vNewKamokuCode)
CONST MEISAI_MAX_NO = 6

    '行番号が最大値 又は 科目コードブレイク時に企業伝票番号をインクリメントする    
    If (rGyouBangou = MEISAI_MAX_NO) Or (rLastKamokuCode <> CLng(vNewKamokuCode)) Then
        '行番号をリセット
        rGyouBangou = 1

        '企業伝票番号をインクリメント
        rDenpyouBangou = rDenpyouBangou + 1

        '前回科目コードを更新
        rLastKamokuCode = CLng(vNewKamokuCode)
    Else
        '行番号をインクリメント
        rGyouBangou = rGyouBangou + 1
    End If

End Sub

'************************************************************************
'*	関数名	  : afInsertTempTableHF
'*	機能概要  : Tempテーブル登録(ヘッダ)
'*	引数	  : vHasuuSetteiData：端数設定
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertTempTableHF(ByVal vHasuuSetteiData())
Dim xSql
Dim xNouhinbi
Dim xJidouKenpinKubun   '自動検品区分

    '自動検品区分を取得
    If Not afGetJidouKenpinKubun(xJidouKenpinKubun) Then
        Exit Function
    End If

    xNouhinbi = afGetNouhinbi

    xSql = ""
    xSql = xSql & "INSERT INTO WJ_受注一括入力_伝票HF (  "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "    , 作成日時 "
    xSql = xSql & "    , 企業CD "
    xSql = xSql & "    , 企業伝票番号 "
'    xSql = xSql & "    , 元企業伝票番号 "
'    xSql = xSql & "    , 仕入先伝票番号 "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 部門CD "
    xSql = xSql & "    , 仕入先CD "
    xSql = xSql & "    , 仕入先営業所CD "
    xSql = xSql & "    , 科目CD "
    xSql = xSql & "    , 発注日 "
    xSql = xSql & "    , 仕入日 "
    xSql = xSql & "    , 精算仕入日 "
    xSql = xSql & "    , 検品区分 "
'    xSql = xSql & "    , 伝票区分 "
'    xSql = xSql & "    , 支払区分 "
    xSql = xSql & "    , 出荷確定ﾌﾗｸﾞ "
    xSql = xSql & "    , 出荷修正ﾌﾗｸﾞ "
'    xSql = xSql & "    , 検品ﾌﾗｸﾞ "
    xSql = xSql & "    , 明細件数 "
    xSql = xSql & "    , 店舗伝票合計金額 "
    xSql = xSql & "    , 店舗伝票外税対象金額 "
    xSql = xSql & "    , 店舗伝票外税消費税金額 "
    xSql = xSql & "    , 伝票合計金額 "
    xSql = xSql & "    , 伝票外税対象金額 "
    xSql = xSql & "    , 伝票外税消費税金額 "
'    xSql = xSql & "    , 伝票発行区分 "
    xSql = xSql & "    , 検品日時 "
'    xSql = xSql & "    , 更新ﾌﾗｸﾞ "
'    xSql = xSql & "    , 摘要設定 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "      WJ_受注一括入力_伝票MF.SESSIONID "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.作成日時 "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.企業CD "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.企業伝票番号 "
    xSql = xSql & "    , " & Request("selTenpo") & "              AS 店舗CD "
    xSql = xSql & "    , " & Request("selBumon") & "              AS 部門CD "
    xSql = xSql & "    , " & Session("WK_ComCD") & "              AS 仕入先CD "
    xSql = xSql & "    , " & afGetEigyoushoCode & "               AS 仕入先営業所CD "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.科目CD "
    xSql = xSql & "    , ''                                       AS 発注日 "
    xSql = xSql & "    , '" & xNouhinbi & "'                      AS 仕入日 "
    xSql = xSql & "    , '" & xNouhinbi & "'                      AS 精算仕入日 "
    xSql = xSql & "    , " & xJidouKenpinKubun & "                AS 検品区分 "
    xSql = xSql & "    , 1                                        AS 出荷確定ﾌﾗｸﾞ "
    xSql = xSql & "    , 1                                        AS 出荷修正ﾌﾗｸﾞ "
    xSql = xSql & "    , COUNT(*)                                 AS 明細件数 "
    xSql = xSql & "    , SUM(WJ_受注一括入力_伝票MF.店舗仕入金額) AS 店舗伝票合計金額 "
    xSql = xSql & "    , SUM(  "
    xSql = xSql & "        CASE WJ_受注一括入力_伝票MF.消費税区分  "
    xSql = xSql & "            WHEN 0 THEN WJ_受注一括入力_伝票MF.店舗仕入金額  "
    xSql = xSql & "            ELSE 0  "
    xSql = xSql & "            END "
    xSql = xSql & "    )                                          AS 店舗伝票外税対象金額 "

    xSql = xSql & "    , DBO.FN_CALCULATEHASUU(  "
    xSql = xSql & "        SUM(  "
    xSql = xSql & "            CASE WJ_受注一括入力_伝票MF.消費税区分  "
    xSql = xSql & "                WHEN 0 THEN WJ_受注一括入力_伝票MF.店舗仕入金額  "
    xSql = xSql & "                ELSE 0  "
    xSql = xSql & "                END "
    xSql = xSql & "        ) * DBO.FN_GETSHOUHIZEIRITU('" & xNouhinbi & "') / 100 "
    xSql = xSql & "        , " & vHasuuSetteiData(2,0) & " "
    xSql = xSql & "        , " & vHasuuSetteiData(3,0) & " "
    xSql = xSql & "    )                                                                            AS 店舗伝票外税消費税金額 "
    xSql = xSql & "    , SUM(WJ_受注一括入力_伝票MF.仕入金額)     AS 伝票合計金額 "
    xSql = xSql & "    , SUM(  "
    xSql = xSql & "        CASE WJ_受注一括入力_伝票MF.消費税区分  "
    xSql = xSql & "            WHEN 0 THEN WJ_受注一括入力_伝票MF.仕入金額  "
    xSql = xSql & "            ELSE 0  "
    xSql = xSql & "            END "
    xSql = xSql & "    )                                          AS 伝票外税対象金額 "
    xSql = xSql & "    , DBO.FN_CALCULATEHASUU(  "
    xSql = xSql & "        SUM(  "
    xSql = xSql & "            CASE WJ_受注一括入力_伝票MF.消費税区分  "
    xSql = xSql & "                WHEN 0 THEN WJ_受注一括入力_伝票MF.仕入金額  "
    xSql = xSql & "                ELSE 0  "
    xSql = xSql & "                END "
    xSql = xSql & "        ) * DBO.FN_GETSHOUHIZEIRITU('" & xNouhinbi & "') / 100 "
    xSql = xSql & "        , " & vHasuuSetteiData(2,0) & " "
    xSql = xSql & "        , " & vHasuuSetteiData(3,0) & " "
    xSql = xSql & "    )                                                                            AS 伝票外税消費税金額 "
    xSql = xSql & "    , ''                                       AS 検品日時 "
    xSql = xSql & "    , '" & Session("LogonID") & "'             AS ﾕｰｻﾞID"  
    xSql = xSql & "    , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) AS 更新日付 "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力_伝票MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力_伝票MF.SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "    AND WJ_受注一括入力_伝票MF.作成日時 = '" & Request("hidSearchStartTime") & "'"
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    WJ_受注一括入力_伝票MF.SESSIONID "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.作成日時 "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.企業CD "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.企業伝票番号 "
    xSql = xSql & "    , WJ_受注一括入力_伝票MF.科目CD "

    'DB更新ログ出力
    Call asPutActionLog("Tempテーブル登録(ヘッダ)",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertTempTableHF","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertTempTableHF = True

End Function

'************************************************************************
'*	関数名	  : afGetJidouKenpinKubun
'*	機能概要  : 自動検品区分を取得
'*	引数	  : rJidouKenpinKubun：自動検品区分
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetJidouKenpinKubun(ByRef rJidouKenpinKubun)
Dim xSql

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗仕入先選択.自動検品区分  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗仕入先選択  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗仕入先選択.企業CD = " & Request("selKigyou")
    xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = " & Request("selTenpo")
    xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCD")

	'SQL実行
	Select Case cfGetSearchData(xSql, rJidouKenpinKubun, False)
	Case SQL_DATA_NONE
        Call asTransition_ErrorScreen(P_CON_MSG_KIGYOU_NODATA)
		Exit Function
	Case SQL_NG
		Call asOutputLogTxt("afGetJidouKenpinKubun", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

	afGetJidouKenpinKubun = True

End Function

'************************************************************************
'*	関数名	  : afGetSiireSaishuuDenpyouBangou
'*	機能概要  : 仕入最終伝票番号を取得
'*	引数	  : rSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetSiireSaishuuDenpyouBangou(ByRef rSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      仕入最終伝票番号  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_企業  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = " & Request("selKigyou")

	'SQL実行
	Select Case cfGetSearchData(xSql, rSiireSaishuuDenpyouBangou, False)
	Case SQL_DATA_NONE
        Call asTransition_ErrorScreen(P_CON_MSG_KIGYOU_NODATA)
		Exit Function
	Case SQL_NG
		Call asOutputLogTxt("afGetSiireSaishuuDenpyouBangou", "meisai.asp", xSql, "")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End Select

	afGetSiireSaishuuDenpyouBangou = True

End Function

'************************************************************************
'*	関数名	  : afUpdateKigyouMastar
'*	機能概要  : 仕入最終伝票番号の更新
'*	引数	  : vSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afUpdateKigyouMastar(ByVal vSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "UPDATE M_企業  "
    xSql = xSql & "SET "
    xSql = xSql & "    仕入最終伝票番号 = " & vSiireSaishuuDenpyouBangou
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = " & Request("selKigyou")

    'DB更新ログ出力
    Call asPutActionLog("仕入最終伝票番号の更新",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afUpdateKigyouMastar","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afUpdateKigyouMastar = True

End Function

'************************************************************************
'*	関数名	  : afInsertUriageDenpyouMF
'*	機能概要  : S_売上伝票MF登録
'*	引数	  : vSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertUriageDenpyouMF(ByVal vSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "INSERT INTO S_売上伝票MF "
    xSql = xSql & "SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "    , 企業伝票番号 + " & vSiireSaishuuDenpyouBangou
    xSql = xSql & "    , 行番号 "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 業者食材CD "
    xSql = xSql & "    , 発注数量 "
    xSql = xSql & "    , 出荷数量 "
    xSql = xSql & "    , 仕入数量 "
    xSql = xSql & "    , 店舗仕入単価 "
    xSql = xSql & "    , 店舗仕入金額 "
    xSql = xSql & "    , 仕入単価 "
    xSql = xSql & "    , 仕入金額 "
    xSql = xSql & "    , 摘要CD "
    xSql = xSql & "    , 摘要文言 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力_伝票MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力_伝票MF.SESSIONID = '" & Session.SessionID & "' "
    xSql = xSql & "    AND WJ_受注一括入力_伝票MF.作成日時 = '" & Request("hidSearchStartTime") & "' "

    'DB更新ログ出力
    Call asPutActionLog("S_売上伝票MF登録",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertUriageDenpyouMF","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertUriageDenpyouMF = True

End Function

'************************************************************************
'*	関数名	  : afInsertUriageDenpyouHF
'*	機能概要  : S_売上伝票HF登録
'*	引数	  : vSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertUriageDenpyouHF(ByVal vSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "INSERT INTO S_売上伝票HF  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "    , 企業伝票番号 + " & vSiireSaishuuDenpyouBangou
    xSql = xSql & "    , 元企業伝票番号 "
    xSql = xSql & "    , 仕入先伝票番号 "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 部門CD "
    xSql = xSql & "    , 仕入先CD "
    xSql = xSql & "    , 仕入先営業所CD "
    xSql = xSql & "    , 科目CD "
    xSql = xSql & "    , 発注日 "
    xSql = xSql & "    , 仕入日 "
    xSql = xSql & "    , 精算仕入日 "
    xSql = xSql & "    , 検品区分 "
    xSql = xSql & "    , 伝票区分 "
    xSql = xSql & "    , 支払区分 "
    xSql = xSql & "    , 店舗伝票合計金額 "
    xSql = xSql & "    , 店舗伝票外税対象金額 "
    xSql = xSql & "    , 店舗伝票外税消費税金額 "
    xSql = xSql & "    , 伝票合計金額 "
    xSql = xSql & "    , 伝票外税対象金額 "
    xSql = xSql & "    , 伝票外税消費税金額 "
    xSql = xSql & "    , 更新日付 AS 確定日時 "
    xSql = xSql & "    , 伝票発行区分 "
    xSql = xSql & "    , 更新ﾌﾗｸﾞ "
    xSql = xSql & "    , '' AS 備考 "
    xSql = xSql & "    , 摘要設定 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力_伝票HF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力_伝票HF.SESSIONID = '" & Session.SessionID & "' "
    xSql = xSql & "    AND WJ_受注一括入力_伝票HF.作成日時 = '" & Request("hidSearchStartTime") & "' "

    'DB更新ログ出力
    Call asPutActionLog("S_売上伝票HF登録",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertUriageDenpyouHF","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertUriageDenpyouHF = True

End Function

'************************************************************************
'*	関数名	  : afInsertNyuushukkaDenpyouMF
'*	機能概要  : S_入出荷予定伝票MF登録
'*	引数	  : vSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertNyuushukkaDenpyouMF(ByVal vSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "INSERT INTO S_入出荷予定伝票MF "
    xSql = xSql & "SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "    , 企業伝票番号 + " & vSiireSaishuuDenpyouBangou
    xSql = xSql & "    , 行番号 "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 業者食材CD "
    xSql = xSql & "    , 発注数量 "
    xSql = xSql & "    , 出荷数量 "
    xSql = xSql & "    , 仕入数量 "
    xSql = xSql & "    , 店舗仕入単価 "
    xSql = xSql & "    , 店舗仕入金額 "
    xSql = xSql & "    , 仕入単価 "
    xSql = xSql & "    , 仕入金額 "
    xSql = xSql & "    , 摘要CD "
    xSql = xSql & "    , 摘要文言 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力_伝票MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力_伝票MF.SESSIONID = '" & Session.SessionID & "' "
    xSql = xSql & "    AND WJ_受注一括入力_伝票MF.作成日時 = '" & Request("hidSearchStartTime") & "' "

    'DB更新ログ出力
    Call asPutActionLog("S_入出荷予定伝票MF登録",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertNyuushukkaDenpyouMF","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertNyuushukkaDenpyouMF = True

End Function

'************************************************************************
'*	関数名	  : afInsertNyuushukkaDenpyouHF
'*	機能概要  : S_入出荷予定伝票HF登録
'*	引数	  : vSiireSaishuuDenpyouBangou：仕入最終伝票番号
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afInsertNyuushukkaDenpyouHF(ByVal vSiireSaishuuDenpyouBangou)
Dim xSql

    xSql = ""
    xSql = xSql & "INSERT INTO S_入出荷予定伝票HF  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "    , 企業伝票番号 + " & vSiireSaishuuDenpyouBangou
    xSql = xSql & "    , 元企業伝票番号 "
    xSql = xSql & "    , 仕入先伝票番号 "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 部門CD "
    xSql = xSql & "    , 仕入先CD "
    xSql = xSql & "    , 仕入先営業所CD "
    xSql = xSql & "    , 科目CD "
    xSql = xSql & "    , 発注日 "
    xSql = xSql & "    , 仕入日 "
    xSql = xSql & "    , 精算仕入日 "
    xSql = xSql & "    , 検品区分 "
    xSql = xSql & "    , 伝票区分 "
    xSql = xSql & "    , 支払区分 "
    xSql = xSql & "    , 出荷確定ﾌﾗｸﾞ "
    xSql = xSql & "    , 出荷修正ﾌﾗｸﾞ "
    xSql = xSql & "    , 検品ﾌﾗｸﾞ "
    xSql = xSql & "    , 明細件数 "
    xSql = xSql & "    , 店舗伝票合計金額 "
    xSql = xSql & "    , 店舗伝票外税対象金額 "
    xSql = xSql & "    , 店舗伝票外税消費税金額 "
    xSql = xSql & "    , 伝票合計金額 "
    xSql = xSql & "    , 伝票外税対象金額 "
    xSql = xSql & "    , 伝票外税消費税金額 "
    xSql = xSql & "    , 伝票発行区分 "
    xSql = xSql & "    , 検品日時 "
    xSql = xSql & "    , 更新ﾌﾗｸﾞ "
    xSql = xSql & "    , 摘要設定 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WJ_受注一括入力_伝票HF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WJ_受注一括入力_伝票HF.SESSIONID = '" & Session.SessionID & "' "
    xSql = xSql & "    AND WJ_受注一括入力_伝票HF.作成日時 = '" & Request("hidSearchStartTime") & "' "

    'DB更新ログ出力
    Call asPutActionLog("S_入出荷予定伝票HF登録",xSql)

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertNyuushukkaDenpyouHF","meisai.asp",xSql,"")
        Call asTransition_ErrorScreen(P_CON_MSG_DATABASE)
		Exit Function
	End If

	afInsertNyuushukkaDenpyouHF = True

End Function

'************************************************************************
'*	関数名	  : afIsShukkaTanni
'*	機能概要  : 数量単位が出荷単位か受注単位かを判断
'*	引数	  : 無し
'*	戻り値    : True:出荷単位、False:受注単位
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afIsShukkaTanni

    If CLng(Request("rdoSuuryouTanni")) = P_CON_SUURYOUTANNI_SHUKKA Then
        afIsShukkaTanni = True
    Else
        afIsShukkaTanni = False
    End If

End Function

'************************************************************************
'*	関数名	  : afIsSearch
'*	機能概要  : 検索か検索以外を判断
'*	引数	  : 無し
'*	戻り値    : True:検索、False:検索以外(ページ遷移or更新)
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afIsSearch

    If Request("hidPageHoukou") = "0" Then
        afIsSearch = True
    Else
        afIsSearch = False
    End If

End Function

'************************************************************************
'*	関数名	  : afIsUpdate
'*	機能概要  : 更新か更新以外を判断
'*	引数	  : 無し
'*	戻り値    : True:更新、False:更新以外(検索orページ遷移)
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afIsUpdate

    If Request("hidUpdateFlag") = "1" Then
        afIsUpdate = True
    Else
        afIsUpdate = False
    End If

End Function

'************************************************************************
'*	関数名	  : afGetEigyoushoCode
'*	機能概要  : 営業所コードを取得
'*	戻り値    : 営業所コード
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetEigyoushoCode
    If Session("wk_BrcCD") = "0" Then
        '営業所選択無しログイン時
        afGetEigyoushoCode = Request("selEigyousho")
    Else
        '営業所選択有りログイン時
        afGetEigyoushoCode = Session("WK_BrcCD")
    End If
End Function

'************************************************************************
'*	関数名	  : afGetNouhinbi
'*	機能概要  : 納品日を取得
'*	戻り値    : 納品日
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Function afGetNouhinbi
    afGetNouhinbi = Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay")
End Function

'************************************************************************
'*	関数名	  : asTransition_ErrorScreen
'*	機能概要  : 遷移(エラー画面)
'*	引数	  : vErrorCode:エラーコード
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asTransition_ErrorScreen(ByVal vErrorCode)
    '待ち画面を閉じる
    Call asClose_WateScreen(False)
%>
<script type="text/javascript">
    location.href = "error.asp?errorCd=<% = vErrorCode %>";
</script>
<%
End Sub

'************************************************************************
'*	関数名	  : asClose_WateScreen
'*	機能概要  : 待ち画面を閉じる
'*	引数	  : vUpdatable(True:更新可能、False:更新不可)
'*	備考	  :
'*	更新履歴  : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asClose_WateScreen(ByVal vUpdatable)
Dim xUpdatable
    If vUpdatable Then
        xUpdatable = "?Updatable=1"
    End If
%>
<script type="text/javascript">
    //コマンド部を読み直す事により待ち画面を閉じる
    parent.fraCommand.location.href = "command.asp<% = xUpdatable %>";
</script>
<%
End Sub
%>