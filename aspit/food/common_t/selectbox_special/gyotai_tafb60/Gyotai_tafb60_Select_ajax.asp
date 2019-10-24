<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/gyotai_tafb60/Gyotai_tafb60_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : GyotaiSelect_ajax.asp
'*  機能概要        : 業態セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.12.8  INCLUDE対応 by 末永
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		    'セレクトボックスのID
	Dim xintMode			    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	    'ログオン企業CD
	Dim xstrLogonUserId	    	'ログオンユーザID
	Dim xintTenpoKubun	    	'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay	    	'基点日
	Dim xlngSelKigyoCd		    '選択企業CD(選択無し時0)
	Dim xintFlgNoSelect	    	'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択無し項目のラベル区分
	Dim xintFlgHacchuBunrui	    '発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType		    '値の持ち方（0:業態CD、1:企業CD8桁+業態CD4桁、その他:エラー）
	Dim xblnDebugMode		    'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	Dim xFlg
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示業態リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(GyotaiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
    '【レビュー】
    '速報データ取込の対象店舗が属する業態のみが憑依されるようにする
    '↓サンプル
    '    SELECT
    '    [M_業態].[企業CD]
    '    ,[M_業態].[業態CD]
    '    ,[M_業態].[業態名称]
    'FROM
    '    [M_業態]
    '    INNER JOIN
    '        (
    '
    'SELECT
    '    [M_店舗].[企業CD]
    '    ,[M_店舗].[業態CD]
    'FROM
    '    [M_店舗]
    '    INNER JOIN
    '        (
    '            SELECT
    '                表示企業CD AS 企業CD
    '                ,表示店舗CD AS 店舗CD
    '                ,表示順
    '                ,表示名称 AS 店舗名称
    '                ,表示店舗区分 AS 店舗区分
    '            FROM
    '                MT_店舗選択表示
    '            WHERE
    '                ﾛｸﾞｵﾝ企業CD = 8201
    '            AND 表示店舗区分 = 0
    '            AND 表示切替日 >= '2016/11/01'
    '        ) AS WK_店舗
    '    ON  WK_店舗.企業CD = [M_店舗].[企業CD]
    '    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]
    '    LEFT JOIN
    '        [M_売上ﾃﾞｰﾀ取込管理]
    '    ON  [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_店舗].[企業CD]
    '    AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = [M_店舗].[店舗CD]
    'WHERE
    '    [M_店舗].[店舗CD] BETWEEN 0 AND 9999
    'AND (
    '        [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1
    '    OR  ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL
    '         AND EXISTS (SELECT *
    '                       FROM M_売上ﾃﾞｰﾀ取込管理 売上
    '                      WHERE 売上.[企業CD] = [M_店舗].[企業CD]
    '                        AND 売上.[店舗CD] = 0
    '                        AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)
    '                     )
    '    )
    '
    '
    '
    '        ) AS 売上
    '    ON  売上.企業CD = [M_業態].[企業CD]
    '    AND  売上.業態CD = [M_業態].業態CD
    'ORDER BY
    '    [M_業態].[企業CD]
    '    ,[M_業態].[業態CD] OPTION(RECOMPILE)
    '
    '検索レイヤーにも反映


	Set xParameterList = New ParameterList
'	xSql = "SELECT"
'	xSql = xSql & " [M_業態].[企業CD]"
'	xSql = xSql & ",[M_業態].[業態CD]"
'	xSql = xSql & ",[M_業態].[業態名称]"
'	xSql = xSql & " FROM [M_業態]"
'	xSql = xSql & " INNER JOIN "
'	xSql = xSql & "(SELECT"
'	xSql = xSql & " 企業CD"
'	xSql = xSql & ",MIN(表示順) AS 表示順"
'	xSql = xSql & " FROM ("
'	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
'	xSql = xSql & ") AS WK_店舗"
'	xSql = xSql & " GROUP BY "
'	xSql = xSql & " 企業CD"
'	xSql = xSql & ") AS WK_企業"
'	xSql = xSql & " ON WK_企業.企業CD = [M_業態].[企業CD]"
'	xSql = xSql & " INNER JOIN("
'	xSql = xSql & " SELECT 企業CD"
'	xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理]"
'	xSql = xSql & " WHERE [売上速報取込ﾌﾗｸﾞ] = 1" 
'	xSql = xSql & " GROUP BY 企業CD"
'	xSql = xSql & " ) AS 売上"
'	xSql = xSql & " ON 売上.企業CD = [M_業態].[企業CD]"
'	If xintMode <> 0 Then
'		xSql = xSql & " WHERE EXISTS "
'		xSql = xSql & "(SELECT * FROM [M_店舗]"
'		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
'		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
'		xSql = xSql & " AND EXISTS "
'		xSql = xSql & "(SELECT * FROM ("
'		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
'		xSql = xSql & ") AS WK_店舗"
'		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
'		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
'		xSql = xSql & ")"
'		xSql = xSql & ")"
'		xFlg = False
'	Else
'		xFlg = True
'	End If
'	If xintFlgHacchuBunrui = 1 Then
'		If xFlg Then
'			xSql = xSql & " WHERE EXISTS "
'		Else
'			xSql = xSql & " AND EXISTS "
'		End If
'		xSql = xSql & "(SELECT * FROM [M_業態発注分類]"
'		xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
'		xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
'		xSql = xSql & ")"
'	End If
'	xSql = xSql & " ORDER BY"
'	xSql = xSql & " WK_企業.表示順"
'	xSql = xSql & ",[M_業態].[企業CD]"
'	xSql = xSql & ",[M_業態].[業態CD]"


	xSql = "SELECT"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"
	xSql = xSql & " FROM [M_業態]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT"
	xSql = xSql & " [M_店舗].[企業CD]"
	xSql = xSql & ",[M_店舗].[業態CD]"
	xSql = xSql & " FROM" 
	xSql = xSql & " [M_店舗]"
	xSql = xSql & " INNER JOIN"	
	xSql = xSql & " ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & " ) AS WK_店舗"
	xSql = xSql & " ON  WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " [M_売上ﾃﾞｰﾀ取込管理]"
    xSql = xSql & " ON  [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN 0 AND 9999"
    xSql = xSql & " AND ("
    xSql = xSql & "      [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & "      OR ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL"
    xSql = xSql & "      AND EXISTS (SELECT *"
    xSql = xSql & "                  FROM [M_売上ﾃﾞｰﾀ取込管理] AS 売上"
    xSql = xSql & "                  WHERE 売上.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "                  AND 売上.[店舗CD] = 0"
    xSql = xSql & "                  AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)"
    xSql = xSql & "      )"
    xSql = xSql & " )"        
	xSql = xSql & " ) AS 売上"
	xSql = xSql & " ON  売上.企業CD = [M_業態].[企業CD]"
	xSql = xSql & " AND  売上.業態CD = [M_業態].業態CD"        
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"

	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(GyotaiSelect_ajax.asp)", "selectbox_param", "True") = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect = 1 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
