<!-- vbscript.asp -->
<%
'************************************************************************
'*  モジュール名	: vbscript.asp
'*  版数			: 001
'*  機能概要		: 検索処理
'*  備考			:
'*  更新履歴		: 2011/03/17 Ver 001 新規作成 by 鈴木
'*					: 2011/04/09 Rev 11.4.9 GSF050対応 by 吉村
'*					: 2011/08/26 Rev 11.8.26 [search_tenpo]をコピー⇒引継ぎ基準日で閉店判断 by M.Iiduka
'*					:            ※場合分けがあるが、現状[gsf040][gsf050]のみで使っている。
'*  　　　　　　　　: Rev 11.10.21 ｼﾞｰ・ｻﾞｰ・SVR対応(GSF050,GHF010以外) by 神田
'*  　　　　　　　　: Rev 11.10.28 GSF042対応を追加 by 神田
'*  　　　　　　　　: Rev 11.11.14 店舗区分対応を追加 by 神田
'************************************************************************
	Dim apSearchTenpo_KigyoCode
	Dim apSearchTenpo_CodeFrom
	Dim apSearchTenpo_CodeTo
	Dim apSearchTenpo_Name
	Dim apSearchTenpo_DispMaxCnt
	Dim apSearchTenpo_KensakuHoukou
	Dim apSearchTenpo_StartNum
	Dim apSearchTenpo_TenpoTbl()
	Dim apSearchTenpo_TenpoCnt
	Dim apSearchTenpo_TenpoKubun
%>	

<%
Function afSearchTenpo_GetTenpoList()
'************************************************************************
'*  関数名		: Function afSearchTenpo_GetTenpoList()
'*  版数		: 001
'*  機能概要	: 店舗のリストを取得
'*  引数		: 
'*  戻り値		: SQL_DATA_NONE : 検索結果なし
'*				: SQL_DATA_DEL  : 他ユーザによる削除
'*				: SQL_NG        : SQLエラー
'*				: その他        : 取得成功
'*  備考		:
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'*				: 2011/04/09 Rev 11.4.9 GSF050対応 by 吉村
'*				: 2011/08/26 Rev 11.8.26 引継ぎ基準日で閉店判断 by M.Iiduka
'*  　　　　　　: Rev 11.10.21 ｼﾞｰ・ｻﾞｰ・SVR対応(GSF050,GHF010以外) by 神田
'************************************************************************
	Dim xSql
	Dim objBASP
	Dim xResult
	Dim xKijunbi
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apSearchTenpo_KigyoCode     = CLng(Trim(CStr(Request("KigyoCode"))))
	apSearchTenpo_CodeFrom      = Trim(CStr(Request("CodeFrom")))
	If apSearchTenpo_CodeFrom = "" Then
		apSearchTenpo_CodeFrom = "0"
	End If
	apSearchTenpo_CodeTo = Trim(CStr(Request("CodeTo")))
	If apSearchTenpo_CodeTo = "" Then
		apSearchTenpo_CodeTo = "9999"
	End If
	apSearchTenpo_Name          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	apSearchTenpo_DispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchTenpo_KensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	apSearchTenpo_StartNum      = CInt(Trim(CStr(Request("StartNum"))))
	
	If CStr(Trim(CStr(Request("Kijunbi")))) = "" Then
		xKijunbi = Format(now, "yyyy/mm/dd")
	Else
		xKijunbi = CStr(Trim(CStr(Request("Kijunbi"))))
	End if
	
	apSearchTenpo_TenpoKubun = CStr(Trim(Request("TenpoKubun")))

	Set objBASP = Nothing
	
	'抽出SQL作成
	xSql = ""
	Select Case Session("PROCID")
		Case "GSF050"
			'selectbox valueの値が"STR(M_店舗.FC区分,1)+STR(M_店舗.店舗区分,1)+REPLACE(STR(M_店舗.業態CD,4),' ',0)+REPLACE(STR(M_店舗.店舗CD,4),' ',0)"
			xSql = xSql & "SELECT M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗名称"
			xSql = xSql & "     , STR(M_店舗.FC区分,1)+STR(M_店舗.店舗区分,1)+REPLACE(STR(M_店舗.業態CD,4),' ',0)+REPLACE(STR(M_店舗.店舗CD,4),' ',0) AS コード"
			xSql = xSql & "  FROM M_店舗"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_店舗.企業CD = " & apSearchTenpo_KigyoCode
			xSql = xSql & "   AND M_店舗.店舗CD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_店舗.店舗CD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & xKijunbi & "'"
			If Cstr(Session("Wk_ComCd")) <> Cstr(apSearchTenpo_KigyoCode) Then
				'ﾛｸﾞｲﾝ企業と選択企業が異なる場合【ｻﾞｰの場合】
				xSql = xSql & "   AND M_店舗.店舗CD IN"
				xSql = xSql & "       (SELECT 店舗CD"
				xSql = xSql & "          FROM M_店舗"
				xSql = xSql & "         WHERE 企業CD = " & apSearchTenpo_KigyoCode
				xSql = xSql & "           AND FCｻﾞｰ企業CD = " & Session("Wk_ComCD") & ")"
			End If
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_店舗.店舗CD"
		Case "GHF010"
			'selectbox valueの値が"店舗CD + 店舗区分"
			xSql = xSql & "SELECT M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗名称"
			xSql = xSql & "     , Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) + Convert(Varchar, M_店舗.店舗区分) AS コード"
			xSql = xSql & "  FROM M_店舗"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_店舗.企業CD = " & apSearchTenpo_KigyoCode
			xSql = xSql & "   AND M_店舗.店舗CD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_店舗.店舗CD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & xKijunbi & "'"
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_店舗.店舗CD"
		Case "GSF042"
			'selectbox valueの値が"店舗CD"　※ｼﾞｰの場合でも！※
			xSql = xSql & "SELECT M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗名称"
			xSql = xSql & "     , M_店舗.店舗CD AS コード"
			xSql = xSql & "  FROM M_店舗"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE (M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
			xSql = xSql & "     OR FCｻﾞｰ企業CD = " & Clng(Session("wk_ComCD")) & ")"
			If Cstr(apSearchTenpo_KigyoCode) = "0" Then
			'企業CD = 0 の場合、自企業とみなす
				xSql = xSql & "   AND M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
			Else
				xSql = xSql & "   AND M_店舗.企業CD = " & apSearchTenpo_KigyoCode
			End If
			xSql = xSql & "   AND M_店舗.店舗CD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_店舗.店舗CD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & xKijunbi & "'"
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_店舗.店舗CD"
		Case Else
			'selectbox valueの値が"店舗CD"
			'ｼﾞｰ・ｻﾞｰ・SVRの場合は"企業CD(8桁)" + "店舗CD(4桁)"
			xSql = xSql & "SELECT M_店舗.店舗CD"
			If Cstr(Right(SESSION("PROCID"),1)) <> "3" Then
				'本部・店舗・ｼﾞｰ・ｻﾞｰ
				xSql = xSql & "     , M_店舗.店舗名称"
			Else
				'SVR
				xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & apSearchTenpo_KigyoCode
				xSql = xSql & "            THEN M_店舗.店舗名称"
				xSql = xSql & "            ELSE M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')'"
				xSql = xSql & "        END AS 店舗名称"
			End If
			Select Case Cstr(Right(SESSION("PROCID"),1))
				Case "0"
				'本部・店舗
					xSql = xSql & "     , M_店舗.店舗CD AS コード"
				Case "1","2","3"
				'ｼﾞｰ・ｻﾞｰ・SVR
					xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS コード"
			End Select
			xSql = xSql & "  FROM M_店舗"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			Select Case Cstr(Right(SESSION("PROCID"),1))
				Case "0"
				'本部・店舗
					xSql = xSql & " WHERE M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
				Case "1"
				'ｼﾞｰ
					xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & Clng(Session("wk_ComCD"))
				Case "2"
				'ｻﾞｰ
					xSql = xSql & " WHERE (M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & "     OR FCｻﾞｰ企業CD = " & Clng(Session("wk_ComCD")) & ")"
				Case "3"
				'SVR
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_SVR担当店舗"
					xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
					xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       M_企業"
					xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD"
					xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
			End Select
			'店舗区分の条件
			Select Case CStr(apSearchTenpo_TenpoKubun)
			Case "0" '店舗
				xSql = xSql & "   AND M_店舗.店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 )"
			Case "2" '店舗+配送
				xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 )"
			Case "3" '本部+配送
				xSql = xSql & "   AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 )"
			End Select
			If Cstr(Right(SESSION("PROCID"),1)) <> "0" And Cstr(Right(SESSION("PROCID"),1)) <> "3" And Cstr(apSearchTenpo_KigyoCode) <> "0" And Cstr(apSearchTenpo_KigyoCode) <> "NOSELECT" Then
			'ｼﾞｰ・ｻﾞｰで企業が選択されている場合
				xSql = xSql & "   AND M_店舗.企業CD = " & apSearchTenpo_KigyoCode
			End If
			xSql = xSql & "   AND M_店舗.店舗CD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_店舗.店舗CD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & xKijunbi & "'"
			xSql = xSql & "  ORDER BY"
			Select Case Cstr(Right(SESSION("PROCID"),1))
				Case "0"
				'本部・店舗
					xSql = xSql & "        M_店舗.店舗CD"
				Case "1"
				'ｼﾞｰ
					xSql = xSql & "        RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
				Case "2"
				'ｻﾞｰ
					xSql = xSql & "        CASE WHEN M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & "             THEN 0"
					xSql = xSql & "             ELSE M_店舗.企業CD"
					xSql = xSql & "         END"
				Case "3"
				'SVR
					xSql = xSql & "        CASE WHEN M_店舗.企業CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & "             THEN 0"
					xSql = xSql & "             ELSE M_店舗.企業CD"
					xSql = xSql & "         END"
			End Select
	End Select
	'SQL実行
	xResult = cfMkSearchTbl(xSql, apSearchTenpo_KensakuHoukou, apSearchTenpo_DispMaxCnt, apSearchTenpo_StartNum, apSearchTenpo_TenpoCnt, apSearchTenpo_TenpoTbl, True)
	
	'結果返却
	afSearchTenpo_GetTenpoList = xResult
	
End Function
%>
