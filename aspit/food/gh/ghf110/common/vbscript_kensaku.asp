<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/haisocommon2.asp"-->
<%
'************************************************************************
'*  ファイル名	: vbscript_kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面の共通関数
'*  備考		:
'*  更新履歴	: 2011/03/31 Ver 001 版数を001とする by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 12.2.14 仕入先セレクトボックスのSQL文をhaisocommon2.aspから取得するように変更 by 田坂
'************************************************************************
	'変数宣言
	Dim agintError		'エラーコード
	Dim aglngKigyoCd	'所属企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim aglngBumonCd	'部門CD
	Dim agstrTenpoNm	'店舗名称
	Dim agstrBumonNm	'部門名称
	Dim aglngKamokuCd	'科目CD
	Dim agstrKamokuNm	'科目名称
	Dim aglngHBunruiCd	'発注分類CD
	Dim agintTenpoKbn	'店舗区分
	Dim agstrBaseDay	'基点日
	Dim agstrHattyuDay	'発注日
	Dim agintDefDisp	'初期表示
	
	Dim agstrHBunruiTbl()	'発注分類保存配列
	Dim agintHBunruiCnt		'検索結果数
	Dim agstrShiireTbl()	'仕入先名保存配列
	Dim agintShiireCnt		'検索結果数
	Dim agblnShiireResult	'検索結果
	Dim agstrDaibunruiTbl()	'大分類名保存配列
	Dim agintDaibunruiCnt	'検索結果数

	Dim apintHBunruiDispKbn					'発注分類選択無し表示区分
	Dim agstrHBunruiTbl_Hyoji()				'発注分類保存配列
	Dim agstrShiireDataTbl_Hyoji()			'仕入先名保存配列
	Dim agstrHBunruiTbl_Combo()				'発注分類保存配列	
	Dim agstrShiireDataTbl_Combo()			'仕入先名保存配列	
	Dim agstrComboFlg
	Dim agstrComboCnt
	Dim agstrSortFlg
	
	Dim apTekiyoDispKbn						'摘要区分使用可否
	
	'直前検索条件
	Dim agZenSearchDispJyoken
	Dim agZenSearchShiiresakiCd
	Dim agZenSearchHBunruiCd
	Dim agZenSearchFoodDBunruiCd
	Dim agZenSearchFoodName
	Dim agZenSearchBaseDate
%>

<%
Function afGetKensakuData()
'************************************************************************
'*  関数名		: Function afGetKensakuData() 
'*  版数		: 001
'*  機能概要	: 検索画面用のデータを取得
'*  引数		: 無し
'*  戻り値		: True:成功、False 失敗
'*  備考		: 
'*  更新履歴	: 2011/03/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
Dim xSql
	
	afGetKensakuData = False
	
	'引継値の設定
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Request("hidTenpoCd")
	agstrTenpoNm   = Request("hidTenpoNm")
	agintTenpoKbn  = Request("hidTenpoKbn")
	aglngHBunruiCd = Request("hidHBunruiCd")
	agstrBaseDay   = Request("hidBaseDay")
	aglngBumonCd   = Request("hidBumonCd")
	aglngKamokuCd  = Request("hidKamokuCd")
	If aglngKamokuCd = "" Then
		aglngKamokuCd = 0
	End If
	agstrHattyuDay = Request("hidHattyuDay")
	agintDefDisp   = Request("hidSyokiHyoji")
	'直前検索条件を取得
	agZenSearchDispJyoken    = Trim(CStr(Request("hidDispJyoken")))
	agZenSearchShiiresakiCd  = Trim(CStr(Request("selShiiresaki")))
	agZenSearchHBunruiCd     = Trim(CStr(Request("selHBunrui")))
	agZenSearchFoodDBunruiCd = Trim(CStr(Request("selDaibunrui")))
	agZenSearchFoodName      = Trim(CStr(Request("txtSyokuzai")))
	'agZenSearchBaseDate      = Request("txtCalender")
	'初期値をセット
	If (agZenSearchDispJyoken <> "0") And (agZenSearchDispJyoken <> "1") Then
		agZenSearchDispJyoken = "0"
	End If
	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		'Androidの場合、店舗名称を取得する
		If Not afGetTenpoName() Then
			Exit Function
		End If
	End If
	
	
	'発注分類選択無し表示区分取得
	If Not afGetHBunruiDispKbn Then
		Exit Function
	End If
	
	'検索条件の発注分類を取得
	If Not afGetHBunrui Then
		Exit Function
	End If

	'部門名称取得	
	If Not afGetBumon Then
		Exit Function
	End If

	'科目名称取得	
	If Not afGetKamoku Then
		Exit Function
	End If
	
	'検索条件の仕入先データ取得
	If Not afGetShiiresaki Then
		Exit Function
	End If
	
	'仕入先別発注分類選択用コンボボックスデータ取得
	If Not afGetComboData Then
		Exit Function
	End If
	
	'検索条件の大分類データ取得
	If Not afGetDaibunrui Then
		Exit Function
	End If
	
	'摘要区分使用可否チェック
	If Not afTekiyoCheck Then
		Exit Function
	End If
	
	'正常終了
	afGetKensakuData = True
	
End Function
%>

<%
Function afGetTenpoName()
'************************************************************************
'*  関数名　　: function afGetTenpoName()
'*  機能概要　: 店舗名称を取得(Androidの場合のみ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.9 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetTenpoName = False
	
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND M_店舗.店舗CD = " & aglngTenpoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrTenpoNm, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoName(vbscript_kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agintError = 99
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpoName = True
	
End Function
%>

<%
Function afGetHBunruiDispKbn()
'************************************************************************
'*  関数名　　: function afGetHBunruiDispKbn() 
'*  版数　　　: 001
'*  機能概要　: 発注分類選択無し表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/09/22 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xTemp
	Dim xOrder()
	Dim xSql

	afGetHBunruiDispKbn = False
	
	xSql = ""
	xSql = xSql & "SELECT OB選択表示区分"
	xSql = xSql & "  FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xOrder, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHBunruiDispKbn(kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apintHBunruiDispKbn=0
		Case SQL_SUCCESS
			apintHBunruiDispKbn=xOrder(0,0)
	End Select
	
	'正常終了
	afGetHBunruiDispKbn = True
	
End Function
%>

<%
Function afGetHBunrui()
'************************************************************************
'*  関数名　　: afGetHBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2002/09/20 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2003/12/12 Ver 002 部門別発注分類対応  by 山村
'*  　　　　　: 2005/07/20 Ver 003 発注分類・仕入先の抽出方法変更  by toho大森
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xSelFlg

	afGetHBunrui = False
	
	xSql = ""
	xSql = xSql & "SELECT 発注分類CD"
	xSql = xSql & "  FROM M_部門発注分類選択"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
			Exit Function
		Case SQL_SUCCESS
			xSelFlg = True
		Case SQL_DATA_NONE
			xSelFlg = False
	End Select
	
	'発注分類表示順の判定情報取得
	xSql = ""
	xSql = xSql & "SELECT 発注分類表示順区分"
	xSql = xSql & "  FROM M_企業修正 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
			Exit Function
		Case SQL_SUCCESS
			agstrSortFlg = xTemp
		Case SQL_DATA_NONE
			agstrSortFlg = 0
	End Select

	'発注分類情報取得
	xSql = ""
	xSql = xSql & "SELECT M_発注分類.発注分類名称"
	xSql = xSql & "     , CONVERT(varchar,M_発注分類.発注分類CD)"
	xSql = xSql & "     , 0"
	If CStr(agstrSortFlg) = "1" Then
		xSql = xSql & "     , RIGHT('000' + CONVERT(VARCHAR,M_発注分類.発注分類CD),4)"
	Else
		xSql = xSql & "     , CONVERT(varchar,M_発注分類.発注分類CD)"
	End If
	xSql = xSql & "  FROM M_発注分類"
	If xSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_部門発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "           AND 部門CD = " & aglngBumonCd
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 1"
		xSql = xSql & "       ) AS WK_部門選択"
		xSql = xSql & "    ON M_発注分類.企業CD=WK_部門選択.企業CD"
		xSql = xSql & "   AND M_発注分類.店舗CD=WK_部門選択.店舗CD"
		xSql = xSql & "   AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD"
	End If
	xSql = xSql & " WHERE M_発注分類.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND M_発注分類.店舗CD = " & aglngTenpoCd
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT '(業態)' + M_業態発注分類.発注分類名称"
	xSql = xSql & "     , 'G' + CONVERT(varchar,M_業態発注分類.発注分類CD)"
	xSql = xSql & "     , 1"
	If CStr(agstrSortFlg) = "1" Then
		xSql = xSql & "     , 'G' + RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4)"
	Else
		xSql = xSql & "     , 'G' + CONVERT(varchar,M_業態発注分類.発注分類CD)"
	End If
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " RIGHT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_業態発注分類.業態CD = M_店舗.業態CD "
	If xSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_部門発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "           AND 部門CD = " & aglngBumonCd
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 0"
		xSql = xSql & "       ) AS WK_部門選択"
		xSql = xSql & "    ON M_店舗.企業CD = WK_部門選択.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_部門選択.店舗CD"
		xSql = xSql & "   AND M_業態発注分類.発注分類CD = WK_部門選択.発注分類CD"
	End If
	xSql = xSql & " WHERE M_業態発注分類.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND M_店舗.店舗CD = " & aglngTenpoCd
	xSql = xSql & " ORDER BY 3,4"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, agstrHBunruiTbl_Hyoji, False)
		Case SQL_DATA_NONE
			ReDim agstrHBunruiTbl_Hyoji(1,0)
			agstrHBunruiTbl_Hyoji(1,0) = "データ無し"
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetHBunrui = True
	
End Function
%>

<%
Function afGetBumon()
'************************************************************************
'*  関数名　　: afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 部門名取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2003/09/04 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	
	afGetBumon = False
	
	xSql = ""
	xSql = xSql & "SELECT 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
	xSql = xSql & "   AND 部門CD = " & aglngBumonCd
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrBumonNm, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agstrBumonNm = "　"
	End Select
	
	'正常終了
	afGetBumon = True
	
End Function
%>

<%
Function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/07/12 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim xSql

	afGetKamoku = False
	
	xSql = ""
	xSql = xSql & "SELECT 科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 科目CD = " & aglngKamokuCd
	xSql = xSql & " ORDER BY 科目CD"
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrKamokuNm, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agstrKamokuNm = "　"
	End Select
	
	'正常終了
	afGetKamoku = True

End Function
%>

<%
Function afGetShiiresaki()
'************************************************************************
'*  関数名　　: afGetShiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/20 Ver 002 発注分類・仕入先の抽出方法変更  by toho大森
'*            : 2008/05/22 Rev 8.5.23 仕入先取引終了日の判断追加対応　by 大庭 
'*            : Rev 12.2.14 SQL文をhaisocommon2.aspから取得するように変更 by 田坂
'************************************************************************
	Dim xSql
	Dim xCnt
	
	afGetShiiresaki = False
	
    'SQL文生成
    xSql = cfGetSql_ShiiresakiSelectBox_Of_SearchCondition(aglngKigyoCd,aglngTenpoCd,agstrBaseDay,True)

	'SQL実行
	agblnShiireResult = cfMkArraySearchData(xSql, xCnt, agstrShiireDataTbl_Hyoji, False)
	Select Case agblnShiireResult
		Case SQL_DATA_NONE
			agintError = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetShiiresaki(kensaku.asp):" & err.Description , "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetShiiresaki = True

End Function
%>

<%
Function afGetComboData()
'************************************************************************
'*  関数名　　: function afGetComboData() 
'*  版数　　　: 001
'*  機能概要　: 仕入先別発注分類選択用コンボボックスデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/04/03 Ver 001 版数を001とする  by 志藤
'*	　　　　　: 2005/09/22 Ver 002 発注分類選択なし制御対応 by toho大森
'*	　　　　　: 2006/10/13 Ver 003 発注条件指定で指定した発注分類を引き継いでいないバグ修正 by 山村
'************************************************************************
	Dim xTempTbl() 
	Dim xTemp
	Dim j
	Dim k
	Dim xCnt
	Dim xFlg
	Dim xIdx
	Dim xSpan
	Dim xResult
	Dim xTempCd

	afGetComboData = False
		
	'仕入先配列作成
	agstrComboFlg = SQL_SUCCESS
	ReDim agstrShiireDataTbl_Combo(2, UBound(agstrShiireDataTbl_Hyoji, 2) + 1)
	'選択なしを初めに設定
	agstrShiireDataTbl_Combo(0, 0) = 0
	agstrShiireDataTbl_Combo(1, 0) = "選択なし"
	If CStr(aglngHBunruiCd) = "0" Then
		agstrShiireDataTbl_Combo(2, 0) = "null"
	Else
		If Len(aglngHBunruiCd) > 4 Then
			agstrShiireDataTbl_Combo(2, 0) = "G" & CLng(Mid(aglngHBunruiCd, 2))
		Else
			agstrShiireDataTbl_Combo(2, 0) = aglngHBunruiCd
		End If
	End If
	xSpan = 1

	For xIdx = 0 To UBound(agstrShiireDataTbl_Hyoji, 2)
		If left(agstrShiireDataTbl_Hyoji(1, xIdx), 1) = "h" Then
			agstrShiireDataTbl_Combo(0, xIdx+xSpan) = 1000000000000 + CCur(Right(agstrShiireDataTbl_Hyoji(1, xIdx), Len(agstrShiireDataTbl_Hyoji(1, xIdx))-1))
		else
			agstrShiireDataTbl_Combo(0, xIdx+xSpan) = agstrShiireDataTbl_Hyoji(1, xIdx)
		end if
		agstrShiireDataTbl_Combo(1, xIdx+xSpan) = agstrShiireDataTbl_Hyoji(0, xIdx)
		agstrShiireDataTbl_Combo(2, xIdx+xSpan) = "null"
	next
	agstrComboCnt = UBound(agstrShiireDataTbl_Combo, 2) + 1
	
	'発注分類が無い時
	if cstr(agstrHBunruiTbl_Hyoji(1,0)) = "データ無し" then
		if cint(apintHBunruiDispKbn)=1 then
			agintError = 2
			exit function
		end if
		redim agstrHBunruiTbl_Combo(3,ubound(agstrShiireDataTbl_Combo,2))
		for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
			agstrHBunruiTbl_Combo(0,xIdx) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
			agstrHBunruiTbl_Combo(1,xIdx) = 0								'発注分類CD
			agstrHBunruiTbl_Combo(2,xIdx) = "選択なし"						'発注分類名
			agstrHBunruiTbl_Combo(3,xIdx) = 0								'規定値フラグ
			agstrShiireDataTbl_Combo(2,xIdx) = 0
		next
		afGetComboData = true
		exit function
	end if
	
	'発注分類配列作成  業店判断ﾌﾗｸﾞ 0:業態 1:店舗
	xStr = "SELECT RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8),"
	xStr = xStr & "分類.発注分類CD, "
	xStr = xStr & "分類.規定値ﾌﾗｸﾞ, "
	xStr = xStr & "'発注分類名' = "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN 分類.業店判断ﾌﾗｸﾞ = 0 THEN '(業態)' + M_業態発注分類.発注分類名称 "
	xStr = xStr & "WHEN 分類.業店判断ﾌﾗｸﾞ = 1 THEN M_発注分類.発注分類名称 "
	xStr = xStr & "ELSE '' END,分類.業店判断ﾌﾗｸﾞ "
	xStr = xStr & "FROM "
	xStr = xStr & "(SELECT M_発注分類選択.企業CD,M_発注分類選択.店舗CD,M_発注分類選択.仕入先CD,"
	xStr = xStr & "M_発注分類選択.発注分類CD,M_発注分類選択.業店判断ﾌﾗｸﾞ,"
	xStr = xStr & "M_発注分類選択.規定値ﾌﾗｸﾞ,M_店舗.業態CD "
	if CStr(agstrSortFlg) = "1" then
		xStr = xStr & ",RIGHT('000' + CONVERT(VARCHAR,M_発注分類選択.発注分類CD),4) 表示順発注分類CD "
	else
		xStr = xStr & ",CONVERT(VARCHAR,M_発注分類選択.発注分類CD) 表示順発注分類CD "
	end if
	xStr = xStr & "FROM M_発注分類選択 "
	xStr = xStr & "INNER JOIN M_店舗 "
	xStr = xStr & "ON M_発注分類選択.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND M_発注分類選択.店舗CD = M_店舗.店舗CD) AS 分類 "
	xStr = xStr & "LEFT JOIN M_発注分類 "
	xStr = xStr & "ON 分類.企業CD = M_発注分類.企業CD "
	xStr = xStr & "AND 分類.店舗CD = M_発注分類.店舗CD "
	xStr = xStr & "AND 分類.発注分類CD = M_発注分類.発注分類CD "
	xStr = xStr & "LEFT JOIN M_業態発注分類 "
	xStr = xStr & "ON 分類.企業CD = M_業態発注分類.企業CD "
	xStr = xStr & "AND 分類.業態CD = M_業態発注分類.業態CD "
	xStr = xStr & "AND 分類.発注分類CD = M_業態発注分類.発注分類CD "
	xStr = xStr & "INNER JOIN M_店舗仕入先選択 "
	xStr = xStr & "ON 分類.企業CD = M_店舗仕入先選択.企業CD "
	xStr = xStr & "AND 分類.店舗CD = M_店舗仕入先選択.店舗CD "
	xStr = xStr & "AND 分類.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xStr = xStr & "WHERE 分類.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 分類.店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "ORDER BY RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8),分類.業店判断ﾌﾗｸﾞ DESC,分類.表示順発注分類CD"
	'SQL実行
	xResult = cfMkArraySearchData(xStr,xTemp,xTempTbl,false)
	select case xResult
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetComboData(kensaku.asp):" & err.Description , "Error", "ghf110")
			agintError = 99
			exit function
		case SQL_DATA_NONE
			redim xTempTbl(0,0)
			xTempTbl(0,0) = "データ無し"
	case SQL_SUCCESS
		
	end select
	
	'発注分類配列を設定
	xCnt = -1
	for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
		'現仕入先が発注分類指定がないか検索
		xFlg = false
		'選択なしを設定
		if cint(apintHBunruiDispKbn)=0 then
			xCnt = xCnt + 1
			redim preserve agstrHBunruiTbl_Combo(3,xCnt)
			agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
			agstrHBunruiTbl_Combo(1,xCnt) = 0									'発注分類CD
			agstrHBunruiTbl_Combo(2,xCnt) = "選択なし"							'発注分類名
			agstrHBunruiTbl_Combo(3,xCnt) = 0									'規定値フラグ
		end if

		if xResult= SQL_SUCCESS	then							
			for j=0 to ubound(xTempTbl,2)
				if cstr(agstrShiireDataTbl_Combo(0,xIdx)) = cstr(xTempTbl(0,j)) then
					for k=0 to ubound(agstrHBunruiTbl_Hyoji,2)
					'指定があるので指定発注分類を登録
						if cstr(xTempTbl(4,j)) = "0" then
							xTempCd = "G" & xTempTbl(1,j)		'発注分類CD
						else
							xTempCd= xTempTbl(1,j)			'発注分類CD
						end if
						if cstr(xTempCd) = cstr(agstrHBunruiTbl_Hyoji(1,k)) then
							xCnt = xCnt + 1
							redim preserve agstrHBunruiTbl_Combo(3,xCnt)
							agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)				'仕入先CD
							if cstr(xTempTbl(4,j)) = "0" then
								agstrHBunruiTbl_Combo(1,xCnt) = "G" & xTempTbl(1,j)		'発注分類CD
							else
								agstrHBunruiTbl_Combo(1,xCnt) = xTempTbl(1,j)			'発注分類CD
							end if
							agstrHBunruiTbl_Combo(2,xCnt) = xTempTbl(3,j)				'発注分類名
							agstrHBunruiTbl_Combo(3,xCnt) = xTempTbl(2,j)				'規定値フラグ
							if cstr(agstrHBunruiTbl_Combo(3,xCnt)) = "1" then
							'規定値設定
								agstrShiireDataTbl_Combo(2,xIdx) = agstrHBunruiTbl_Combo(1,xCnt)
							end if
						end if
						xFlg = true
					next
				end if
			next
		end if
		if xFlg = false then
		'指定がないので企業選択の全発注分類を登録
			for k=0 to ubound(agstrHBunruiTbl_Hyoji,2)
				xCnt = xCnt + 1
				redim preserve agstrHBunruiTbl_Combo(3,xCnt)
				agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
				agstrHBunruiTbl_Combo(1,xCnt) = agstrHBunruiTbl_Hyoji(1,k)		'発注分類CD
				agstrHBunruiTbl_Combo(2,xCnt) = agstrHBunruiTbl_Hyoji(0,k)		'発注分類名
				if cstr(aglngHBunruiCd) = cstr(agstrHBunruiTbl_Hyoji(1,k)) then
					agstrHBunruiTbl_Combo(3,xCnt) = 1							'規定値フラグ
				else
					agstrHBunruiTbl_Combo(3,xCnt) = 0							'規定値フラグ
				end if
				if cstr(agstrHBunruiTbl_Combo(3,xCnt)) = "1" then
				'規定値設定
					agstrShiireDataTbl_Combo(2,xIdx) = agstrHBunruiTbl_Combo(1,xCnt)
				end if
			next
		end if
	next
	
	'正常終了
	afGetComboData = True
	
End Function
%>

<%
Function afGetDaibunrui()
'************************************************************************
'*  関数名　　: afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	
	afGetDaibunrui = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 大分類名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, agintDaibunruiCnt, agstrDaibunruiTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDaibunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetDaibunrui = True
	
End Function
%>


<%
Function afTekiyoCheck()
'************************************************************************
'*  関数名　　: afTekiyoCheck() 
'*  版数　　　: 001
'*  機能概要　: 適用可否チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xValue

	afTekiyoCheck = False
	
	xSql = ""
	xSql = xSql & "SELECT 摘要区分"
	xSql = xSql & "  FROM M_摘要管理"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql &   " AND 摘要区分 > 0"
	'SQL実行
	Select Case cfGetSearchData(xSql, xValue, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afTekiyoCheck(kensaku.asp):" & err.Description , "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_SUCCESS 
			apTekiyoDispKbn = 1
		Case Else
			apTekiyoDispKbn = 0
	End Select
	
	'正常終了
	afTekiyoCheck = True

End Function
%>
