<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: body.asp
'*  機能概要	: 検索及び検索結果表示
'*  備考		: 
'*  更新履歴	:              新規作成
'*				: Rev 13.10.30 ASPIT使用終了日+1年を過ぎていないメーカーが検索されない不具合を修正 by 田坂
'*              : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">
</head>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
%>
<body bgcolor="papayawhip">
</body>
</html>
<%
End Sub
%>

<%
Sub asEditTable()
'************************************************************************
'*  関数名　　: Sub asEditTable() 
'*  機能概要　: 検索処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　:              新規作成
'*            : Rev 13.10.30 ASPIT使用終了日+1年を過ぎていないメーカーが検索されない不具合を修正 by 田坂
'*            : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'************************************************************************
	Dim xSql	'SQL文格納変数
    Dim xblnFlgFinet
		
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] AS メーカー名"
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他 "
	'結合テーブル（ログイン種別別）
	Select Case CStr(Session("WK_ComType"))
		Case CON_SIIRE
            'ファイネットに参加しているかどうかを取得
	        If Not afIsFinet_Shiire(CStr(Session("WK_ComCd")), xblnFlgFinet) Then
                Exit Sub
	        End If
			'業者ログイン
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT ASPITﾒｰｶｰCD"
			xSql = xSql & "             , メーカーコード"
			xSql = xSql & "             , メーカープライベートコード"
			xSql = xSql & "             , 共通商品コード"
			xSql = xSql & "             , MAX(指定業者CD) AS 指定業者CD"
			xSql = xSql & "          FROM M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
			xSql = xSql & "         WHERE (   M_FDBﾒｰｶｰ登録商品.指定業者CD = 0"
			xSql = xSql & "                OR M_FDBﾒｰｶｰ登録商品.指定業者CD = " & Session("WK_ComCd")
			xSql = xSql & "               )"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               ASPITﾒｰｶｰCD"
			xSql = xSql & "             , メーカーコード"
			xSql = xSql & "             , メーカープライベートコード"
			xSql = xSql & "             , 共通商品コード"
			xSql = xSql & "       ) TEMP_FDBﾒｰｶｰ登録商品"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = 0"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = TEMP_FDBﾒｰｶｰ登録商品.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = TEMP_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = TEMP_FDBﾒｰｶｰ登録商品.共通商品コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
			xSql = xSql & "    ON TEMP_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD                = M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
			xSql = xSql & "   AND TEMP_FDBﾒｰｶｰ登録商品.メーカーコード             = M_FDBﾒｰｶｰ登録商品.メーカーコード"
			xSql = xSql & "   AND TEMP_FDBﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
			xSql = xSql & "   AND TEMP_FDBﾒｰｶｰ登録商品.共通商品コード             = M_FDBﾒｰｶｰ登録商品.共通商品コード"
			xSql = xSql & "   AND TEMP_FDBﾒｰｶｰ登録商品.指定業者CD                 = M_FDBﾒｰｶｰ登録商品.指定業者CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDBASPIT使用期間"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
			'               ↓↓↓ WHERE句 ↓↓↓
			xSql = xSql & " WHERE ("
			'                         自社登録情報
			xSql = xSql & "           M_FDB商品情報_商品基本他.業者CD = " & Session("WK_ComCd")
			'                         メーカーがASPIT上で登録した情報
			xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用開始日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用開始日 = ''"
			xSql = xSql & "                     THEN '0000/00/00'"
			xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
			xSql = xSql & "                 END <= '" & Format(now(),"yyyy/mm/dd") & "'"
			xSql = xSql & "            AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用終了日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用終了日 = ''"
			xSql = xSql & "                     THEN '9999/99/99'"
			xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
			xSql = xSql & "                 END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'" 'ASPIT使用終了日+1年を表示対象とする
			xSql = xSql & "           )"
			If xblnFlgFinet Then
			    '                         ファイネットからの登録情報 ※業者がファイネットに参加している場合のみ表示
			    xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD      = 0"
			    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ         = 1"
			    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ         = 0"
			    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD        = 0"
			    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ   = 0"
			    xSql = xSql & "           )"
			Else
			    '                         ファイネットからの登録情報 ※業者がファイネットに参加していない場合
			    xSql = xSql & "                OR (    M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ         = 1"
			    xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.指定業者CD IN(" & Session("WK_ComCd") & ")"
		        xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ   = 1"
			    xSql = xSql & "                   )"				
			End If
			xSql = xSql & "       )"
		Case Else
			'企業ログイン
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT M_FDB公開商品.*"
			xSql = xSql & "          FROM M_FDB公開商品 WITH(NOLOCK)"
			xSql = xSql & "         WHERE EXISTS"
			xSql = xSql & "               (SELECT *"
			xSql = xSql & "                  FROM M_FDB公開商品 WK_TBL WITH(NOLOCK) "
			xSql = xSql & "                 WHERE M_FDB公開商品.業者CD                     = WK_TBL.業者CD"
			xSql = xSql & "                   AND M_FDB公開商品.メーカーコード             = WK_TBL.メーカーコード"
			xSql = xSql & "                   AND M_FDB公開商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
			xSql = xSql & "                   AND M_FDB公開商品.共通商品コード             = WK_TBL.共通商品コード"
			xSql = xSql & "                   AND (   WK_TBL.企業CD = " & Session("WK_ComCd")
			xSql = xSql & "                        OR WK_TBL.企業CD = 0"
			xSql = xSql & "                       )"
			xSql = xSql & "                HAVING M_FDB公開商品.企業CD = MAX(WK_TBL.企業CD)"
			xSql = xSql & "               )"
			xSql = xSql & "       ) M_FDB公開商品"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB公開商品.業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB公開商品.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB公開商品.メーカープライベートコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB公開商品.共通商品コード"		
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT " & Session("WK_ComCd") & " AS 企業CD"
			xSql = xSql & "             , M_FDB商品関連.業者CD"
			xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
			xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
			xSql = xSql & "                    ELSE 0 END AS 変換業者CD"
			xSql = xSql & "             , M_FDB商品関連.業者食材CD"
			xSql = xSql & "             , M_FDB商品関連.メーカーコード"
			xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "             , M_FDB商品関連.共通商品コード"
			xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "         WHERE EXISTS"
			xSql = xSql & "               (SELECT *"
			xSql = xSql & "                  FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
			xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
			xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
			xSql = xSql & "                   AND (   WK_TBL.企業CD = " & Session("WK_ComCd")
			xSql = xSql & "                        OR WK_TBL.企業CD = 0"
			xSql = xSql & "                       )"
			xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
			xSql = xSql & "               )"
			xSql = xSql & "       ) M_FDB商品関連"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_業者企業食材"
			xSql = xSql & "    ON (M_FDB商品関連.企業CD = 0 OR M_FDB商品関連.企業CD = M_業者企業食材.企業CD) "
			xSql = xSql & "   AND M_FDB商品関連.業者CD = M_業者企業食材.業者CD "
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
			xSql = xSql & " WHERE (1 = 1)"
			'FDBログイン時のみ
			If request("hidKbn") = "1" Then
			    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
			End If
	End Select
	'FDBログイン時→TOHOの業者食材にひもづくもののみ
	If request("hidKbn") = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	'メーカー名称
	If Trim(CStr(Request("txtKana"))) <> "" Then
		xSql = xSql & " AND (   M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] like '%" & Trim(CStr(Request("txtKana"))) & "%'"
		xSql = xSql & "      OR M_FDB商品情報_商品基本他.[メーカー名（正式メーカーカナ名）] like '%" & Trim(CStr(Request("txtKana"))) & "%'"
		xSql = xSql & "     )"
	End If
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] Is Not Null"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] <> ''"
	'企業ログイン時、自社登録商品情報も含める
	If ((CStr(Session("WK_ComType")) = "3") Or (CStr(Session("WK_ComType")) = "4")) Then
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       [メーカー名（正式メーカー名）] AS メーカー名"
		xSql = xSql & "  FROM M_FDB商品情報_商品基本他_企業"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
		xSql = xSql & "   AND [メーカー名（正式メーカー名）] Is Not Null"
		xSql = xSql & "   AND [メーカー名（正式メーカー名）] <> ''"
		'メーカー名称
		If Trim(CStr(Request("txtKana"))) <> "" Then
			xSql = xSql & " AND (   M_FDB商品情報_商品基本他_企業.[メーカー名（正式メーカー名）] like '%" & Trim(CStr(Request("txtKana"))) & "%'"
			xSql = xSql & "      OR M_FDB商品情報_商品基本他_企業.[メーカー名（正式メーカーカナ名）] like '%" & Trim(CStr(Request("txtKana"))) & "%'"
			xSql = xSql & "     )"
		End If
	End If
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       メーカー名"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	Select Case agintResultFlg
		Case SQL_DATA_NONE
			'データ無し処理
			Call asNullHTML
		Case SQL_DATA_DEL
			'他ユーザからのデータ削除時の処理
			Call asDelHTML
		Case SQL_NG
			'DBエラー時の処理
			Call asErrorHTML		
		Case Else
			'HTML文作成
			Call asEditHTML
	End Select
End Sub

Function afIsFinet_Shiire(vstrSiireCd, ByRef vblnFinetFlg)
'************************************************************************
'*  関数名　　: afIsFinet_Shiire() 
'*  版数　　　: 001
'*  機能概要　: Finet参加仕入先かどうかを取得する
'*  引数　　　: vstrSiireCd  : 対象仕入先CD
'*      　　　: vblnFinetFlg : Finet参加区分(OUT) -- True:参加 False:不参加
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: Rev 14. 9.12 新規作成  by 末永
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

	afIsFinet_Shiire = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD"
	xSql = xSql & "  FROM M_仕入先 WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = " & vstrSiireCd
	xSql = xSql & "   AND FINET使用区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,True)
		Case SQL_NG
		    Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			'データ無し ⇒ 参加していない
			vblnFinetFlg = False
		Case SQL_SUCCESS
			'データあり ⇒ 参加している
			vblnFinetFlg = True
	End Select
	
	'正常終了
	afIsFinet_Shiire = True
End Function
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'*          　: Rev 13.6.6 メニュー別商品情報画面からの処理追加  by 土井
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" 
				style="width:80px;height:23px;background-color:tomato;color:white;" disabled>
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled
				style="width:80px;height:23px;background-color:tomato;color:white;">
				</td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iMakerNm){
// Rev 13.6.6 edit
// Rev 13.10.9 edit
<%If (Right(Trim(CStr(SESSION("PROCID"))), 3) = "180") Or (Right(Trim(CStr(SESSION("PROCID"))), 3) = "030") Then%>
	parent.window.opener.parent.fraKensaku_k.frmKensaku.hidMakerName.value = iMakerNm;
	top.window.close();
<%Else%>
    var ren = parent.window.opener.parent.fraMeisai.frmMeisai.selMakerName.length;
		
	for (i = 0 ; i < ren ; i++) {
		if (parent.window.opener.parent.fraMeisai.frmMeisai.selMakerName.options[i].text==iMakerNm) {
		    return;
		}
	}
	
	parent.window.opener.parent.fraMeisai.frmMeisai.selMakerName.length++;	
	var ren = ren + 1;
    
	parent.window.opener.parent.fraMeisai.frmMeisai.selMakerName.options[ ren - 1 ].text = iMakerNm;

	if (ren == 0 ){
	    parent.window.opener.parent.fraMeisai.frmMeisai.selMakerName.options[ ren ].text = "";
    }

	iMakerNm.value = "";

<%End If%>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************
Dim apintIndex

	%>
<table width="320px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr align="center">
		<td nowrap height="15px" class="tdHead">
		<font color="white">件数：
		<strong color="white"><% = agintTotalData %></strong>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font></td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table width="320px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<!--名称ラベル-->
		<tr>
			<td colspan="3" WIDTH="100%" align="center" class="tdHead">
				<font color="white">名称</font>
			</td>
		</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr class="tdData">
			<!--メーカー名-->
			<td><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>');"><%= cfSetSpace(agvalTblData(0,apintIndex)) %></a></td>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
<%
Sub asEditBack()
%>
		<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKbn" value="<% = Request("hidKbn") %>">
		</form>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKbn" value="<% = Request("hidKbn") %>">
		</form>
<%
End Sub
%>
