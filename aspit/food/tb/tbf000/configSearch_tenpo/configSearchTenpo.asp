<%@ Language=VBScript %>
<% Option Explicit %>

<!-- configSearchTenpo.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
'<!--#INCLUDE FILE="configSearchTenpoList_html.asp"-->
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="../../tbf000/configSearch_tenpo/configSearchList_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: configSearchTenpo.asp
'*  機能概要	: 勤怠ポータル（環境設定（セキュリティ設定））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 14.10.14 includeの見直し　by 江崎
'************************************************************************

Dim apintPortal_FcMode			'-- FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
Dim apstrPortal_UserID			'-- ﾕｰｻﾞID
Dim apstrPortal_LogonKigyoCD	'-- ﾛｸﾞｵﾝ企業CD
Dim apstrMeisai_KitenDay		'-- 基点日
Dim apintPortal_SearchMode		'-- 店舗検索モード(3:セキュリティ設定、5:警告条件設定）

'■リスト表示用
Dim apSearchTenpo_Houkou		'検索方向
Dim apSearchTenpo_DispMaxCnt	'表示件数
Dim apSearchTenpo_RcdNumber		'レコードナンバー

Dim apSearchTenpo_ConfigPW		'パスワード設定
Dim apSearchTenpo_ConfigFnc		'機能設定
Dim apSearchTenpo_ConfigWD		'警告詳細設定
Dim apSearchTenpo_TenpoCnt		'件数
Dim apSearchTenpo_TenpoTbl()	'検索結果データ

Dim apSearchTenpo_Result
	

	call afMain
	
%>
<%
Sub afMain()
'************************************************************************
'*  関数名		: Function afMain() 
'*  機能概要	: セキュリティ設定画面の検索レイヤー（検索条件）HTMLを生成する
'*	引数		: vSearchType	：検索タイプ
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit sub
	End If

	apintPortal_FcMode			= CInt(Right(Session("PROCID"),1))
	apstrPortal_SessionID		= SESSION("PROCID")
	apstrPortal_UserID			= Trim(CStr(Session("LogonId")))
	apstrPortal_LogonKigyoCD	= Trim(CStr(Session("wk_ComCd")))
	apstrMeisai_KitenDay		= Trim(CStr(Request("hidKitenDay")))
	apintPortal_SearchMode		= Trim(CStr(Request("SearchType")))

	call afSearchTenpo_GetTenpoList()

end Sub	
%>

<%
Function afSearchTenpo_GetTenpoList()
'************************************************************************
'*	関数名			: Function afSearchTenpo_GetTenpoList
'*	機能概要		: 店舗のリストを取得
'*	引数			: なし
'*  戻り値			: SQL_DATA_NONE : 検索結果なし
'*					: SQL_DATA_DEL  : 他ユーザによる削除
'*					: SQL_NG        : SQLエラー
'*					: その他        : 取得成功
'*	備考			:
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim xStartDay
Dim objBASP
Dim xResult
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xKigyoCd				= CLng(Trim(CStr(Request("KigyoCd"))))
	xCodeFrom				= Trim(CStr(Request("CodeFrom")))
	xCodeTo					= Trim(CStr(Request("CodeTo")))
	xCodeType				= CInt(Trim(CStr(Request("CodeType"))))
	xName					= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType				= CInt(Trim(CStr(Request("NameType"))))
	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定
		apSearchTenpo_ConfigPW	= CInt(Trim(CStr(Request("ConfigPW"))))
		apSearchTenpo_ConfigFnc	= CInt(Trim(CStr(Request("ConfigFnc"))))
	case 7	'-- 警告詳細設定
		apSearchTenpo_ConfigWD	= CInt(Trim(CStr(Request("ConfigWD"))))
	End select
	
	apSearchTenpo_DispMaxCnt	= CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchTenpo_Houkou		= CInt(Trim(CStr(Request("Houkou"))))
	apSearchTenpo_RcdNumber		= CLng(Trim(CStr(Request("RcdNumber"))))
	
	Set objBASP = Nothing
	
	xStr = afGetSql_Security(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType)
	
	'SQL実行
	apSearchTenpo_Result = cfMkSearchTbl(xStr, _
							apSearchTenpo_Houkou, _
							apSearchTenpo_DispMaxCnt, _
							apSearchTenpo_RcdNumber, _
							apSearchTenpo_TenpoCnt, _
							apSearchTenpo_TenpoTbl, _
							True)
		
	Select Case apSearchTenpo_Result
	Case SQL_DATA_NONE
		Call asSearchTenpo_MessageHtml("検索データはありませんでした")
	Case SQL_DATA_DEL
		Call asSearchTenpo_MessageHtml("ユーザによりデータが削除されています<br>検索をやり直してください")
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afSearchTenpo_GetTenpoList(configSearch_Tenpo.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPortal_SessionID)
		Call asSearchTenpo_MessageHtml("処理がタイムアウトになりました。<br>時間をおいて再度実行してください")
	Case Else
		Call asConfigSearchListTenpoHtml()
	End Select
		
End Function
%>

<%
Function afGetSql_Security(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType)
'************************************************************************
'*	関数名			: Function afGetSql_Security
'*	版数			: 001
'*	機能概要		: M_勤怠基本ｶｳﾝﾄ単価設定を検索するSQLの作成
'*	引数			: なし
'*  戻り値			: SQL文字列
'*	備考			:
'*  更新履歴		: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xBaseKigyoCd
Dim xFCFlg
Dim xWhere
Dim xString
Dim xTenpoKbn

	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定
		xTenpoKbn = 2
	case 7	'-- 警告詳細設定
		xTenpoKbn = 9
	End select
	
	'■企業基本設定の参照企業CDをセット
	xBaseKigyoCd = xKigyoCd
	'-- FCｼﾞｰﾛｸﾞｲﾝ時
	if apintPortal_FcMode = 1 then
		
		'-- FC店舗設定を取得
		xSql = ""
		xSql = xSql & " SELECT ＦＣ店舗設定"
		xSql = xSql & " FROM M_企業修正"
		xSql = xSql & " WHERE 企業CD = " & apstrPortal_LogonKigyoCD
	
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetSql_Security(configSearch_Tenpo.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			Exit Function
		End Select

		xFCFlg = Cint(xTempTbl(0, 0))
		'-- 「FC店舗設定=1」の場合、企業基本設定はﾛｸﾞｲﾝ企業（FCｵｰﾅｰ企業)の設定
		if xFCFlg = 1 then
			xBaseKigyoCd = apstrPortal_LogonKigyoCD
		end if
	end if

	xStr = ""
	'店舗CD条件
	If xCodeType = 0 And xCodeFrom <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD = " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeFrom <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD >= " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeTo <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD <= " & xCodeTo
	End If
	'店舗名称条件
	If xNameType = 0 And xName <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗名称 LIKE '%" & xName & "%'"
	End If
	If xNameType = 1 And xName <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗名称 = '" & xName & "'"
	End If
	If xNameType = 2 And xName <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗名称 LIKE '" & xName & "%'"
	End If
	If xNameType = 3 And xName <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗名称 LIKE '%" & xName & "'"
	End If
	xWhere = xStr

	xStr =					"SELECT"
	xStr = xStr &			"  対象店舗TBL.企業CD"
	xStr = xStr &			", 対象店舗TBL.店舗CD"
	xStr = xStr &			", 対象店舗TBL.名称"
	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定
		xStr = xStr &		", CASE WHEN M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ.店舗CD IS NULL THEN '' ELSE '有' END AS ﾊﾟｽﾜｰﾄﾞ設定有無"
		xStr = xStr &		", CASE WHEN 機能設定店舗共通TBL.店舗CD IS NULL THEN '' ELSE '有' END AS 店舗共通機能設定有無"
		xStr = xStr &		", CASE WHEN 機能設定店舗個別TBL.店舗CD IS NULL THEN '' ELSE '有' END AS 店舗個別機能設定有無"
	case 7	'-- 警告詳細設定
		xStr = xStr &		", CASE WHEN 警告詳細設定TBL.店舗CD IS NULL THEN '' ELSE '有' END AS 警告詳細設定有無"
	End select

	'-- FROM
	xStr = xStr &			" FROM"
	'-- 店舗ﾃﾞｰﾀ
	xStr = xStr &			" ("
	xStr = xStr &			"  SELECT M_店舗.企業CD"
	xStr = xStr &			" , M_店舗.店舗CD"
	xStr = xStr &			" , 店舗名称 AS 名称"
	xStr = xStr &			"  FROM M_店舗"
	'-- 閉店店舗対応
	xStr = xStr &			" INNER JOIN"
	xStr = xStr &			"       (" & cfGetSelectedTenpoSubQuery(apintPortal_FcMode, apstrPortal_LogonKigyoCD, apstrPortal_UserID, xTenpoKbn, apstrMeisai_KitenDay, xKigyoCd, 0)
	xStr = xStr &			"       ) WK_企業"
	xStr = xStr &			"    ON M_店舗.企業CD = WK_企業.企業CD"
	xStr = xStr &			"   AND M_店舗.店舗CD = WK_企業.店舗CD"
	xStr = xStr &			"  WHERE M_店舗.企業CD = " & xKigyoCd
	'-- 店舗検索条件
	xStr = xStr & xWhere
	'-- 共通（基本）ﾃﾞｰﾀ
	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定
		xString = "店舗共通"
	case 7	'-- 警告詳細設定
		xString = "企業基本設定"
	End select
	xStr = xStr &			" UNION"
	xStr = xStr &			" SELECT " & xBaseKigyoCd & " AS 企業CD,0 AS 店舗CD,'" & xString & "' AS 名称"
	xStr = xStr &			"  FROM M_企業"
	xStr = xStr &			" ) AS 対象店舗TBL"
	
	'-- JOIN
	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定
		'-- JOIN（パスワード設定）
		xStr = xStr &			" LEFT JOIN M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ"
		xStr = xStr &			"   ON M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ.企業CD = 対象店舗TBL.企業CD"
		xStr = xStr &			"  AND M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ.店舗CD = 対象店舗TBL.店舗CD"

		'-- JOIN（機能設定：店舗共通ﾃﾞｰﾀ）
		xStr = xStr & " LEFT JOIN"
		xStr = xStr & "  ("
		xStr = xStr & "		SELECT"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理.企業CD"
		xStr = xStr & "			,M_ﾒﾆｭｰ使用権限管理.店舗CD"
		xStr = xStr & "		FROM"
		xStr = xStr & "     ("
		xStr = xStr & "         SELECT"
		xStr = xStr & "             *"
		xStr = xStr & "         FROM"
		xStr = xStr & "             M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
		xStr = xStr & "         WHERE"
		xStr = xStr & "                 (ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
		xStr = xStr & "						OR ｼｽﾃﾑID = " & SYS_PORTAL_ID_SHIFT & ")"
		xStr = xStr & "     ) M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ定義"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ定義.GPID = 4"
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ管理"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
		xStr = xStr & "			AND M_ﾒﾆｭｰ管理.企業CD = " & xKigyoCd
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾒﾆｭｰ使用権限管理.GPID = M_ﾒﾆｭｰ定義.GPID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.LinkURL = M_ﾒﾆｭｰ定義.LinkURL"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.企業CD = M_ﾒﾆｭｰ管理.企業CD"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.利用者区分 = 4"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.店舗CD = 0"
		xStr = xStr & "		GROUP BY"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理.企業CD"
		xStr = xStr & "			,M_ﾒﾆｭｰ使用権限管理.店舗CD"
		xStr = xStr & " ) 機能設定店舗共通TBL"
		xStr = xStr & "	ON"
		xStr = xStr & "		機能設定店舗共通TBL.企業CD = 対象店舗TBL.企業CD"
		xStr = xStr & " AND 機能設定店舗共通TBL.店舗CD = 対象店舗TBL.店舗CD"
		'-- JOIN（機能設定：店舗個別ﾃﾞｰﾀ）
		xStr = xStr & " LEFT JOIN"
		xStr = xStr & "  ("
		xStr = xStr & "		SELECT"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理.企業CD"
		xStr = xStr & "			,M_ﾒﾆｭｰ使用権限管理.店舗CD"
		xStr = xStr & "		FROM"
		xStr = xStr & "     ("
		xStr = xStr & "         SELECT"
		xStr = xStr & "             *"
		xStr = xStr & "         FROM"
		xStr = xStr & "             M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
		xStr = xStr & "         WHERE"
		xStr = xStr & "                 (ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
		xStr = xStr & "						OR ｼｽﾃﾑID = " & SYS_PORTAL_ID_SHIFT & ")"
		xStr = xStr & "     ) M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ定義"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ定義.GPID = 4"
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ管理"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
		xStr = xStr & "			AND M_ﾒﾆｭｰ管理.企業CD = " & xKigyoCd
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾕｰｻﾞ"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾒﾆｭｰ管理.企業CD = M_ﾕｰｻﾞ.企業CD"
		xStr = xStr & "			AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID"
		xStr = xStr & "			AND M_ﾕｰｻﾞ.企業CD = " & xKigyoCd
		xStr = xStr & "     INNER JOIN"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理"
		xStr = xStr & "			ON"
		xStr = xStr & "				M_ﾒﾆｭｰ使用権限管理.GPID = M_ﾒﾆｭｰ定義.GPID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.LinkURL = M_ﾒﾆｭｰ定義.LinkURL"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.企業CD = M_ﾒﾆｭｰ管理.企業CD"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.利用者区分 = 4"
		xStr = xStr & "			AND M_ﾒﾆｭｰ使用権限管理.店舗CD <> 0"
		xStr = xStr & "		GROUP BY"
		xStr = xStr & "			M_ﾒﾆｭｰ使用権限管理.企業CD"
		xStr = xStr & "			,M_ﾒﾆｭｰ使用権限管理.店舗CD"
		xStr = xStr & " ) 機能設定店舗個別TBL"
		xStr = xStr & "	ON"
		xStr = xStr & "		機能設定店舗個別TBL.企業CD = 対象店舗TBL.企業CD"
		xStr = xStr & " AND 機能設定店舗個別TBL.店舗CD = 対象店舗TBL.店舗CD"
		
	case 7	'-- 警告詳細設定
		'-- JOIN（警告詳細設定ﾃﾞｰﾀ）
		xStr = xStr & " LEFT JOIN"
		xStr = xStr & "  ("
		xStr = xStr & "		SELECT"
		xStr = xStr & "			M_企業変形詳細.企業CD"
		xStr = xStr & "			,M_企業変形詳細.店舗CD"
		xStr = xStr & "		FROM"
		xStr = xStr & "			M_企業変形詳細"
		xStr = xStr & "     WHERE"
		xStr = xStr & "			M_企業変形詳細.企業CD = " & xKigyoCd
		xStr = xStr & "		GROUP BY"
		xStr = xStr & "			M_企業変形詳細.企業CD"
		xStr = xStr & "			,M_企業変形詳細.店舗CD"
		'-- FCｼﾞｰﾛｸﾞｲﾝ時で、「FC店舗設定=1」の場合、企業基本設定はﾛｸﾞｲﾝ企業（FCｵｰﾅｰ企業)の設定
		if apintPortal_FcMode = 1 and xFCFlg = 1 then
			
			'-- UNION
			xStr = xStr & "		UNION"
			'-- 企業基本設定
			xStr = xStr & "		SELECT"
			xStr = xStr & "			M_企業変形詳細.企業CD"
			xStr = xStr & "			,M_企業変形詳細.店舗CD"
			xStr = xStr & "		FROM"
			xStr = xStr & "			M_企業変形詳細"
			xStr = xStr & "     WHERE"
			xStr = xStr & "				M_企業変形詳細.企業CD = " & apstrPortal_LogonKigyoCD
			xStr = xStr & "			AND M_企業変形詳細.店舗CD = 0"
		end if
		xStr = xStr & " ) 警告詳細設定TBL"
		xStr = xStr & "	ON"
		xStr = xStr & "		警告詳細設定TBL.企業CD = 対象店舗TBL.企業CD"
		xStr = xStr & " AND 警告詳細設定TBL.店舗CD = 対象店舗TBL.店舗CD"	
	End select

	'-- WHERE
	select case apintPortal_SearchMode
	case 3	'-- セキュリティ設定

		if Not(apSearchTenpo_ConfigPW = 2 and apSearchTenpo_ConfigFnc = 2) then
			xStr = xStr & " WHERE 対象店舗TBL.店舗CD = 0"
		end if
	
		'-- パスワード設定条件
		Select Case apSearchTenpo_ConfigPW
		Case 0
			xStr = xStr &		"	OR ((M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ.店舗CD IS NOT NULL)"
		Case 1
			xStr = xStr &		"	OR ((M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ.店舗CD IS NULL)"
		End Select
		if apSearchTenpo_ConfigPW <> 2 and apSearchTenpo_ConfigFnc = 2 then
				xStr = xStr & " )"
		end if	
	
		'-- 機能設定条件
		Select Case apSearchTenpo_ConfigFnc
		Case 0
			if apSearchTenpo_ConfigPW = 2 then
				xStr = xStr & " OR"
			else
				xStr = xStr & " AND"
			end if
			xStr = xStr &		" (機能設定店舗個別TBL.店舗CD IS NOT NULL)"
		Case 1
			if apSearchTenpo_ConfigPW = 2 then
				xStr = xStr & " OR"
			else
				xStr = xStr & " AND"
			end if
			xStr = xStr &		" (機能設定店舗個別TBL.店舗CD IS NULL)"
		End Select
		if apSearchTenpo_ConfigPW <> 2 and apSearchTenpo_ConfigFnc <> 2 then
				xStr = xStr & " )"
		end if

	case 7	'-- 警告詳細設定
	
		Select Case apSearchTenpo_ConfigWD
		Case 0
			xStr = xStr & " WHERE	対象店舗TBL.店舗CD = 0"
			xStr = xStr & "		OR	(警告詳細設定TBL.店舗CD IS NOT NULL)"
		Case 1
			xStr = xStr & " WHERE	対象店舗TBL.店舗CD = 0"
			xStr = xStr & "		OR	(警告詳細設定TBL.店舗CD IS NULL)"
		Case else
		End Select

	End select

	'-- ORDER BY
	xStr = xStr &			" ORDER BY"
	xStr = xStr &			"	対象店舗TBL.店舗CD"

	afGetSql_Security = xStr
	
End Function
%>

<%
Function afGetGetsudoStartDate(vKigyoCd)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	版数			: 001
'*	機能概要		: 月度開始日を取得
'*	引数			: vKigyoCd：企業CD
'*  戻り値			: 月度開始日または今日の日付
'*	備考			:
'*  更新履歴		: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xStartDay
Dim xEndDay
	
	afGetGetsudoStartDate = Format(Now, "yyyy/mm/dd")
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, false)
	Case SQL_NG,SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetGetsudoStartDate(configSearch_Tenpo.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPortal_SessionID)
		Call asSearchTenpo_MessageHtml("処理がタイムアウトになりました。<br>時間をおいて再度実行してください")
		Exit Function
	Case Else
		'SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
	End Select
	
End Function
%>

<%
Sub asSearchTenpo_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名		: Sub asSearchTenpo_MessageHtml
'*	機能概要	: 検索結果メッセージHTMLを出力
'*	引数		: xstrMessage：メッセージ
'*	備考		:
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

