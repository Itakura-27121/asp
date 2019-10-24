<%
'************************************************************************
'*  ファイル名  : vbscript.asp
'*  機能概要    : 共通関数
'*  備考        :
'*  更新履歴    : 2011/03/25 Ver 001 版数を001とする by 鈴木
'*              : Rev 11.10.4  複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 12.1.6   マルチ端末対応リリース時のレスポンス悪化対応 by 田坂
'*              : Rev 12.1.31  食材の取扱終了日が正しく判別されないバグ修正 by 鈴木
'*              : Rev 12.6.12  発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*            　: Rev 13.2.25  適正在庫自動発注対応 by tamura
'************************************************************************

'■定数宣言
Const G_CON_PHASE_SHIIRE = 0	'フェーズ - 仕入先別発注
Const G_CON_PHASE_NOUHIN = 1	'フェーズ - 仕入先別発注(納品日指定)
Const G_CON_PHASE_SYOKUZAI = 2	'フェーズ - 食材別発注
	
'■共通変数
'********* 各ページ共通 *********
Dim agDispPhase			'フェーズ
Dim agintError			'エラー処理コード
Dim aglngKigyoCd		'企業コード
Dim aglngTenpoCd		'店舗コード
Dim aglngBumonCd		'部門CD
Dim agstrHBunruiCd		'発注分類CD
Dim agstrShiireCd		'仕入先CD
Dim apstrHaisoCd		'配送ﾊﾟﾀｰﾝCD
Dim aglngKamokuCd		'科目CD
Dim agintAutokbn		'自動発注区分
Dim apstrNouhinKbn		'納品区分(0:通常, 1:当日)
Dim agstrHacchuDay		'発注日
Dim agstrNouhinDay		'納品日
Dim apstrDispBaseDay	'表示基点日
Dim agstrTanaoroshiDay	'棚卸日

'********* 検索画面 *********
Dim agintTenpoHonbuFlg	'店舗起動or本部起動
Dim agstrDefaultDisp	'初期表示区分
Dim agstrTenpoNm		'店舗名称
Dim agstrBumonNm		'部門名称
Dim agstrKamokuNm		'科目名称
Dim agBumonSelFlg		'部門発注分類(ﾃﾞｰﾀ有無ﾌﾗｸﾞ)
Dim agHJyokyoWkTime		'発注状況一覧のワーク作成時間
'発注入力項目設定
Const G_CON_COUNT = 25	'最大表示項目数
Dim agDispOrder(24)
'Const G_CON_COUNT = 34	'最大表示項目数
'Dim agDispOrder(33)
Dim agintHBunruiDispKbn
'検索条件
Dim agstrHBunruiTbl_Hyoji()			'発注分類保存配列
Dim agstrShiireDataTbl_Hyoji()		'仕入先名保存配列
Dim agstrDaibunruiDataTbl_Hyoji()	'大分類名保存配列
Dim agstrComboFlg
Dim agstrComboCnt
Dim agstrHBunruiTbl_Combo()			'発注分類保存配列
Dim agstrShiireDataTbl_Combo()		'仕入先名保存配列
'直前検索条件
Dim agZenSearchShiiresakiCd
Dim agZenSearchHBunruiCd
Dim agZenSearchFoodDBunruiCd
Dim agZenSearchFoodName

'********* 明細画面 *********
Dim aglngUserCd			'ユーザCD
Dim aglngDaibunruiCd	'大分類CD
Dim aglngChikuCd		'地区CD
Dim agstrWkTime			'WK登録用作成日時
Dim agstrWkID			'SESSIONID
Dim agstrHyojiTbl()		'表示配列
Dim agstrZenBumonTbl()	'全部門発注量配列
Dim agErrCnt			'更新不可仕入先件数
Dim agintJissekiFlg		'前週実績表示区分
Dim agstrHaisoKbn		'配送区分(0:通常仕入先, 1:配送部門)
Dim agstrSyokuzaiName	'食材名
Dim agstrSyokuzaiKana	'食材ｶﾅ名
Dim agstrChkTime		'更新チェック時間
Dim agstrZensyuRiyou	'前週実績使用選択フラグ
Dim agstrTitleHyojiFlg	'タイトルに「自動計算分」「前週実績」を表示するか判定するフラグ
Dim agstrfrmName
Dim agstrKirikaeTime
Dim agResWKTime
'ページ用変数
Dim agintHyojiKensu		'1ページの最大表示件数
Dim agstrHyojiResult	'改ページ判断フラグ
Dim aglngRecNum			'ページのレコードナンバー
Dim aglngRecCnt			'検索結果データ総数
Dim aglngSelPage		'件数のﾍﾟｰｼﾞ

%>

<%
'************************************************************************
'                          検索画面向け共通処理
'************************************************************************
%>

<%
Function afGetKensakuData_Common()
'************************************************************************
'*  関数名		: Function afGetKensakuData_Common() 
'*  版数		: 001
'*  機能概要	: 検索画面用のデータを取得
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		: 
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*            　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	
	afGetKensakuData_Common = False
	
	'引継値取得
	aglngKigyoCd       = Session("wk_ComCD")
	aglngTenpoCd       = Request("hidTenpoCd")
	agintTenpoHonbuFlg = Request("hidTenpoHonbuFlg")
	agstrHBunruiCd     = Request("hidHBunruiCd")
	agstrHacchuDay     = Request("hidHacchuDay")
	aglngBumonCd       = Request("hidBumonCd")
	agDispPhase        = Request("hidDispPhase")
	agstrDefaultDisp   = Request("hidSyokiHyoji")
	agstrShiireCd      = Request("hidShiireCd")
	agstrNouhinDay     = Request("hidNouhinDay")
	apstrNouhinKbn     = Request("hidNouhinKbn")	'納品区分(0:通常, 1:当日)
	apstrHaisoCd       = Request("hidHaisoPtn")
	apstrDispBaseDay   = Request("hidBaseDay")
	aglngKamokuCd      = Request("hidKamoku")
	'agstrWkTime        = Request("hidWkTime")		'ワークファイル登録用作成日時
	agHJyokyoWkTime    = Request("hidHJyokyoWkTime")
	agstrTanaoroshiDay = Request("hidTanaoroshiBi")
	If aglngKamokuCd = "" Then
		aglngKamokuCd = 0
	End If
	'直前検索値取得
	agZenSearchShiiresakiCd  = Request("selShiiresaki")
	agZenSearchHBunruiCd     = Request("selHBunrui")
	agZenSearchFoodDBunruiCd = Request("selDaibunrui")
	agZenSearchFoodName      = Request("txtSyokuzaiName")
	
	'店舗名取得
	If Not afGetTenpoName_Common(aglngKigyoCd, aglngTenpoCd) Then
		Exit Function
	End If
	
	'表示項目の表示順取得
	If Not afGetDispOrder_Common(aglngKigyoCd) Then
		Exit Function
	End If
	
	'検索条件の発注分類を取得
	If Not afGetHacchuBunrui_Common(aglngKigyoCd, aglngTenpoCd, aglngBumonCd) Then
		Exit Function
	End If
	
	'自動発注区分取得
	If Not afGetAutohaccyu_Common(aglngKigyoCd, aglngTenpoCd) Then
		Exit Function
	End If
	
	'部門名称取得	
	If Not afGetBumon_Common(aglngKigyoCd, aglngTenpoCd, aglngBumonCd) Then
		Exit Function
	End If
	
	'科目名称取得
	If Not afGetKamoku_Common(aglngKigyoCd, aglngKamokuCd) Then
		Exit Function
	End If
	
	'検索条件の仕入先データ取得
	If Not afGetShiiresaki_Common(aglngKigyoCd, aglngTenpoCd, agstrShiireCd, agstrHacchuDay, agDispPhase) Then
		Exit Function
	End If
	
	'仕入先別発注分類選択用コンボボックスデータ取得
	If Not afGetComboData_Common(aglngKigyoCd, aglngTenpoCd) Then
		Exit Function
	End If
	
	'検索条件の大分類データ取得
	If Not afGetDaiBunrui_Common(aglngKigyoCd) Then
		Exit Function
	End If
	
	'正常終了
	afGetKensakuData_Common = True
	
End Function
%>

<%
Function afGetTenpoName_Common(xKigyoCode, xTenpoCode)
'************************************************************************
'*  関数名		: Function afGetTenpoName_Common() 
'*  版数		: 001
'*  機能概要	: 表示データを取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTenpoName_Common = False
	
	xSql = ""
	xSql = xSql & "SELECT 店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "   AND 店舗CD = " & xTenpoCode
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrTenpoNm, False)
		Case SQL_DATA_NONE
			agintError = 98
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoName_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetTenpoName_Common = True
	
End Function
%>


<%
Function afGetDispOrder_Common(xKigyoCode)
'************************************************************************
'*  関数名		: Function afGetDispOrder_Common() 
'*  版数		: 001
'*  機能概要	: 表示項目表示順を取得
'*  引数		: xKigyoCode : 企業コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xCnt
	Dim xTemp
	Dim xOrder()
	
	afGetDispOrder_Common = False
	
	xSql = ""
	xSql = xSql & "SELECT 摘要"			'agDispOrder(0)
	xSql = xSql & "     , 食材名称"		'agDispOrder(1)
	xSql = xSql & "     , ﾒﾆｭｰ分"		'agDispOrder(2)
	xSql = xSql & "     , 自動計算分"	'agDispOrder(3)
	xSql = xSql & "     , 単位"			'agDispOrder(4)
	xSql = xSql & "     , 発注量"		'agDispOrder(5)
	xSql = xSql & "     , 発注済量"		'agDispOrder(6)
	xSql = xSql & "     , 発注単位"		'agDispOrder(7)
	xSql = xSql & "     , 入数"			'agDispOrder(8)
	xSql = xSql & "     , 納品日"		'agDispOrder(9)
	xSql = xSql & "     , 発注方法"		'agDispOrder(10)
	xSql = xSql & "     , 在庫数"		'agDispOrder(11)
	xSql = xSql & "     , 発注点"		'agDispOrder(12)
	xSql = xSql & "     , 定量数"		'agDispOrder(13)
	xSql = xSql & "     , 適正在庫"		'agDispOrder(14)
	xSql = xSql & "     , 安全在庫"		'agDispOrder(15)
	xSql = xSql & "     , 反映期限"		'agDispOrder(16)
	xSql = xSql & "     , 単価"			'agDispOrder(17)
	xSql = xSql & "     , 金額"			'agDispOrder(18)
	xSql = xSql & "     , 前週実績"		'agDispOrder(19)
	xSql = xSql & "     , 前回発注日"	'agDispOrder(20)
	xSql = xSql & "     , 前回実績"		'agDispOrder(21)
	xSql = xSql & "     , 仕入先名"		'agDispOrder(22)
	xSql = xSql & "     , 大分類名"		'agDispOrder(23)
	xSql = xSql & "     , 食材ｺｰﾄﾞ"		'agDispOrder(24)
	xSql = xSql & "     , OB選択表示区分"	'agintHBunruiDispKbn
	xSql = xSql & "  FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xOrder, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDispOrder_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			For xIdx = 0 To G_CON_COUNT - 1
				agDispOrder(xIdx) = xIdx
			Next
			agintHBunruiDispKbn = 0
		Case SQL_SUCCESS
			For xIdx = 0 To G_CON_COUNT - 1
				xCnt=0
				If CInt(xOrder(xIdx, 0)) = 0 Then
					agDispOrder(xIdx) = G_CON_COUNT + 1
				Else
					For xJdx = 0 To G_CON_COUNT - 1
						If CInt(xOrder(xJdx, 0)) < CInt(xOrder(xIdx, 0)) Or _
						  (CInt(xJdx) < CInt(xIdx) And CInt(xOrder(xJdx, 0)) = CInt(xOrder(xIdx, 0))) Then
							xCnt = xCnt + 1
						End If
					Next
					agDispOrder(xIdx) = xCnt
				End If
			Next
			agintHBunruiDispKbn = xOrder(G_CON_COUNT, 0)
	End Select
	
	'正常終了
	afGetDispOrder_Common = True
	
End Function
%>


<%
Function afGetHacchuBunrui_Common(xKigyoCode, xTenpoCode, xBumonCode)
'************************************************************************
'*  関数名		: Function afGetHacchuBunrui_Common() 
'*  版数		: 001
'*  機能概要	: 検索条件の発注分類を取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xCnt
	Dim xSql
	Dim xTemp

	afGetHacchuBunrui_Common = False
	
	'部門発注分類のデータ有無チェック
	xSql = ""
	xSql = xSql & "SELECT 発注分類CD"
	xSql = xSql & "  FROM M_部門発注分類選択"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "   AND 店舗CD = " & xTenpoCode 
	xSql = xSql & "   AND 部門CD = " & xBumonCode 
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_SUCCESS
			agBumonSelFlg = true
		Case SQL_DATA_NONE
			agBumonSelFlg = false
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHacchuBunrui_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
	End Select
	
	'発注分類データ取得
	xSql = ""
	xSql = xSql & "SELECT M_発注分類.発注分類名称"
	xSql = xSql & "     , CONVERT(varchar,M_発注分類.発注分類CD)"
	xSql = xSql & "     , 0"
	xSql = xSql & "  FROM M_発注分類 "
	If agBumonSelFlg = True Then
		xSql = xSql & "INNER JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_部門発注分類選択"
		xSql = xSql & "        WHERE 企業CD = " & xKigyoCode
		xSql = xSql & "          AND 店舗CD = " & xTenpoCode
		xSql = xSql & "          AND 部門CD = " & xBumonCode
		xSql = xSql & "          AND 業店判断ﾌﾗｸﾞ = 1"
		xSql = xSql & "      ) AS WK_部門選択 "
		xSql = xSql & "   ON M_発注分類.企業CD = WK_部門選択.企業CD"
		xSql = xSql & "  AND M_発注分類.店舗CD = WK_部門選択.店舗CD"
		xSql = xSql & "  AND M_発注分類.発注分類CD = WK_部門選択.発注分類CD"
	End If
	xSql = xSql & " WHERE M_発注分類.企業CD = " & xKigyoCode
	xSql = xSql & "   AND M_発注分類.店舗CD = " & xTenpoCode
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT '(業態)' + M_業態発注分類.発注分類名称"
	xSql = xSql & "     , 'G' + CONVERT(varchar,M_業態発注分類.発注分類CD)"
	xSql = xSql & "     , 1"
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " RIGHT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_業態発注分類.業態CD = M_店舗.業態CD "
	If agBumonSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_部門発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & xKigyoCode
		xSql = xSql & "           AND 店舗CD = " & xTenpoCode
		xSql = xSql & "           AND 部門CD = " & xBumonCode
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 0"
		xSql = xSql & "       ) AS WK_部門選択"
		xSql = xSql & "    ON M_店舗.企業CD = WK_部門選択.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_部門選択.店舗CD"
		xSql = xSql & "   AND M_業態発注分類.発注分類CD = WK_部門選択.発注分類CD"
	End If
	xSql = xSql & " WHERE M_業態発注分類.企業CD = " & xKigyoCode
	xSql = xSql & "   AND M_店舗.店舗CD = " & xTenpoCode 
	xSql = xSql & " ORDER BY 3,2"
	'SQL実行
	Select case cfMkArraySearchData(xSql, xTemp, agstrHBunruiTbl_Hyoji, False)
		Case SQL_DATA_NONE
			Redim agstrHBunruiTbl_Hyoji(1,0)
			agstrHBunruiTbl_Hyoji(1,0) = "データ無し"
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHacchuBunrui_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetHacchuBunrui_Common = True
	
End Function
%>

<%
Function afGetAutohaccyu_Common(xKigyoCode, xTenpoCode)
'************************************************************************
'*  関数名		: Function afGetAutohaccyu_Common() 
'*  版数		: 001
'*  機能概要	: 自動発注区分取得を取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*  更新履歴	: Rev 11.11.9 ﾏﾙﾁ端末対応(ﾀﾌﾞﾚｯﾄ・ｽﾏﾎは自動発注無しに) by 神田
'*          　  : Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xSql
	
	afGetAutohaccyu_Common = False
	
	xSql = ""
	xSql = xSql & "SELECT 自動発注区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "   AND 店舗CD = " & xTenpoCode
	Select Case cfGetSearchData(xSql, agintAutokbn, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetAutohaccyu_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agintError = 12
			Exit Function
		Case Else
			'If cfEqDeviceType(G_CON_DEVICE_PC) Then
				'PCの場合
				If CInt(agintAutokbn) = 0 Then
					agintAutokbn=0
				Else
					agintAutokbn=1
				End If
			'Else
				'ﾀﾌﾞﾚｯﾄ・ｽﾏﾎの場合、『自動発注無し』で固定
			'	agintAutokbn = 0
			'End If
	End Select
	
	'正常終了
	afGetAutohaccyu_Common = True
	
End Function
%>

<%
Function afGetBumon_Common(xKigyoCode, xTenpoCode, xBumonCode)
'************************************************************************
'*  関数名		: Function afGetBumon_Common() 
'*  版数		: 001
'*  機能概要	: 部門名取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*			    : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'************************************************************************
	Dim xSql

	afGetBumon_Common = False

	'(引継ぎ)部門CD=0で(引継ぎ)部門別入力区分=1の場合、部門名"全部門"を表示する
	If afIsZenBumon() Then
		agstrBumonNm = "全部門"
	
		'正常終了
		afGetBumon_Common = True
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "   AND 店舗CD = " & xTenpoCode
	xSql = xSql & "   AND 部門CD = " & xBumonCode
	Select Case cfGetSearchData(xSql, agstrBumonNm, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agstrBumonNm = "　"
	End Select
	
	'正常終了
	afGetBumon_Common = True
	
End Function
%>

<%
Function afGetKamoku_Common(xKigyoCode, xKamokuCode)
'************************************************************************
'*  関数名		: Function afGetKamoku_Common() 
'*  版数		: 001
'*  機能概要	: 科目名取得
'*  引数		: xKigyoCode  : 企業コード
'*				: xKamokuCode : 科目コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql

	afGetKamoku_Common = False
	
	If xKamokuCode = "" Or aglngKamokuCd = "0" Then
		agstrKamokuNm = "　"
		afGetKamoku_Common = True
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "   AND 科目CD = " & xKamokuCode
	xSql = xSql & "   AND 集計区分 = 0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       科目CD"
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrKamokuNm, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKamoku_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetKamoku_Common = True

End Function
%>

<%
Function afGetShiiresaki_Common(xKigyoCode, xTenpoCode, xShiireCode, xHacchuDate, xPhase)
'************************************************************************
'*  関数名		: Function afGetShiiresaki_Common() 
'*  版数		: 001
'*  機能概要	: 検索条件の仕入先データ取得
'*  引数		: xKigyoCode  : 企業コード
'*				: xTenpoCode  : 店舗コード
'*				: xShiireCode : 仕入先コード
'*				: xHacchuDate : 発注日
'*				: xPhase      : フェーズ
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*			    : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*			    : Rev 12.1.6 マルチ端末対応リリース時のレスポンス悪化対応 by 田坂
'************************************************************************
	Dim xSql
	Dim xCnt	
	
	afGetShiiresaki_Common = False
	'M_企業仕入先から仕入先取得
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先略称"
	xSql = xSql & "     , (RIGHT('000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,M_店舗仕入先選択.仕入先CD),8))"
	xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "     , M_店舗仕入先選択.優先順位"
	xSql = xSql & "     , 1"
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	If CInt(xPhase) = G_CON_PHASE_SHIIRE Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM WH_発注状況一覧"
		xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "           AND 作成日時  = '" & agHJyokyoWkTime & "'"
		xSql = xSql & "           AND 発注日    = '" & xHacchuDate & "'"
		xSql = xSql & "           AND 選択      = 1"
		xSql = xSql & "           AND 仕入先CD <> 999999999"
		xSql = xSql & "       ) AS WH_指定仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = WH_指定仕入先.仕入先CD"
	End If 
	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & xKigyoCode
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & xTenpoCode
	If CInt(xPhase) = G_CON_PHASE_NOUHIN then
		If left(xShiireCode, 1) = "h" Then
			xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = 0 "
		Else
			xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = " & xShiireCode
		End If
	Else
		xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= '" & xHacchuDate & "'"
	End If
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '(配送)' + M_店舗.店舗名称"
	xSql = xSql & "     , 'h' + convert(varchar,M_店舗.店舗CD)"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 2"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_店舗 "
	xSql = xSql & "         WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "           AND 店舗CD <> " & xTenpoCode
	xSql = xSql & "           AND 店舗区分 = 2 "
	If CInt(xPhase) = G_CON_PHASE_NOUHIN Then
		If left(xShiireCode, 1) = "h" Then
			xSql = xSql & "   AND 店舗CD = " & Mid(xShiireCode, 2)
		Else
			xSql = xSql & "   AND 店舗CD = 0" 
		End If
	End If 
	xSql = xSql & "       ) AS M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_配送店舗設定"
	xSql = xSql & "         WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "           AND 店舗CD = " & xTenpoCode
	xSql = xSql & "       ) M_配送店舗設定"
	xSql = xSql & "    ON M_店舗.企業CD = M_配送店舗設定.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_配送店舗設定.配送部門CD"
	If CInt(xPhase) = G_CON_PHASE_SHIIRE then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM WH_発注状況一覧"
		xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "           AND 作成日時 = '" & agHJyokyoWkTime & "'"
		xSql = xSql & "           AND 発注日 = '" & xHacchuDate & "'"
		xSql = xSql & "           AND 選択 = 1"
		xSql = xSql & "           AND 仕入先CD = 999999999"
		xSql = xSql & "           AND 配送部門CD <> " & xTenpoCode
		xSql = xSql & "       ) AS WH_指定仕入先"
		xSql = xSql & "    ON M_店舗.店舗CD = WH_指定仕入先.配送部門CD"
	End If 
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '(配送)'+WK_配送.店舗名称"
	xSql = xSql & "     , 'h' + convert(varchar,VM_店舗.配送部門CD)"
	xSql = xSql & "     , VM_店舗.配送部門CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 2"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 配送部門CD"
	xSql = xSql & "          FROM VM_店舗使用食材"
	xSql = xSql & "         WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "           AND 配送部門CD <> 0"
	xSql = xSql & "           AND 店舗CD = " & xTenpoCode 
	If CInt(xPhase) = G_CON_PHASE_NOUHIN Then
		If left(xShiireCode,1) = "h" Then
			xSql = xSql & "   AND 配送部門CD = " & Mid(xShiireCode,2)
		End If
	End If 
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD,店舗CD,配送部門CD"
	xSql = xSql & "       ) VM_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE 企業CD = " & xKigyoCode
	xSql = xSql & "           AND 店舗区分 = 2"
	xSql = xSql & "       ) WK_配送"
	xSql = xSql & "    ON VM_店舗.企業CD = WK_配送.企業CD"
	xSql = xSql & "   AND VM_店舗.配送部門CD = WK_配送.店舗CD"
	If CInt(xPhase) = G_CON_PHASE_SHIIRE Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM WH_発注状況一覧"
		xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "           AND 作成日時  = '" & agHJyokyoWkTime & "'"
		xSql = xSql & "           AND 発注日    = '" & xHacchuDate & "'"
		xSql = xSql & "           AND 選択      = 1"
		xSql = xSql & "           AND 仕入先CD  = 999999999"
		xSql = xSql & "           AND 配送部門CD <> " & xTenpoCode
		xSql = xSql & "       ) AS WH_指定仕入先 "
		xSql = xSql & "    ON VM_店舗.配送部門CD = WH_指定仕入先.配送部門CD"
	End If 
	xSql = xSql & " WHERE VM_店舗.配送部門CD <> VM_店舗.店舗CD"
	xSql = xSql & "   AND IsNull(WK_配送.企業CD,0) <> 0"
	xSql = xSql & " ORDER BY 5,4,3"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, agstrShiireDataTbl_Hyoji, False)
		Case SQL_DATA_NONE
			agintError = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetShiiresaki_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetShiiresaki_Common = True
	
End Function
%>

<%
Function afGetComboData_Common(xKigyoCode, xTenpoCode)
'************************************************************************
'*  関数名		: Function afGetComboData_Common() 
'*  版数		: 001
'*  機能概要	: 仕入先別発注分類選択用コンボボックスデータ取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2002/04/03 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xSql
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

	afGetComboData_Common = False
	
	'仕入先配列作成
	agstrComboFlg = SQL_DATA_NONE
	
	If CInt(agDispPhase) = G_CON_PHASE_SYOKUZAI Then
		ReDim agstrShiireDataTbl_Combo(2, UBound(agstrShiireDataTbl_Hyoji, 2) + 1)
		'選択なしを初めに設定
		agstrShiireDataTbl_Combo(0,0) = 0
		agstrShiireDataTbl_Combo(1,0) = "選択なし"
		agstrShiireDataTbl_Combo(2,0) = "null"
		xSpan=1
	Else
		ReDim agstrShiireDataTbl_Combo(2, UBound(agstrShiireDataTbl_Hyoji, 2))
		xSpan = 0
	End If
	For xIdx = 0 To UBound(agstrShiireDataTbl_Hyoji,2)
		If Left(agstrShiireDataTbl_Hyoji(1, xIdx), 1) = "h" Then
			agstrShiireDataTbl_Combo(0, xIdx+xSpan) = 1000000000000 + CCur(Right(agstrShiireDataTbl_Hyoji(1, xIdx), Len(agstrShiireDataTbl_Hyoji(1, xIdx)) - 1))
		Else
			agstrShiireDataTbl_Combo(0, xIdx+xSpan) = agstrShiireDataTbl_Hyoji(1, xIdx)
		End If
		agstrShiireDataTbl_Combo(1, xIdx+xSpan) = agstrShiireDataTbl_Hyoji(0, xIdx)
		agstrShiireDataTbl_Combo(2, xIdx+xSpan) = "null"
	Next
	agstrComboCnt = UBound(agstrShiireDataTbl_Combo, 2) + 1
	
	'発注分類が無い時
	If CStr(agstrHBunruiTbl_Hyoji(1,0)) = "データ無し" Then
		If CInt(agintHBunruiDispKbn) = 1 Then
			agintError = 14
			Exit Function
		End If
		ReDim agstrHBunruiTbl_Combo(3, UBound(agstrShiireDataTbl_Combo, 2))
		agstrComboFlg = SQL_SUCCESS
		For xIdx = 0 To UBound(agstrShiireDataTbl_Combo, 2)
			agstrHBunruiTbl_Combo(0,xIdx) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
			agstrHBunruiTbl_Combo(1,xIdx) = 0								'発注分類CD
			agstrHBunruiTbl_Combo(2,xIdx) = "選択なし"						'発注分類名
			agstrHBunruiTbl_Combo(3,xIdx) = 0								'規定値フラグ
			agstrShiireDataTbl_Combo(2,xIdx) = 0
		Next
		afGetComboData_Common = True
		Exit Function
	End If
	
	'発注分類配列作成  業店判断ﾌﾗｸﾞ 0:業態 1:店舗
	xSql = ""
	xSql = xSql & "SELECT RIGHT('0000'+CONVERT(VARCHAR, M_店舗仕入先選択.優先順位), 4) + RIGHT('00000000'+CONVERT(VARCHAR, 分類.仕入先CD), 8)"
	xSql = xSql & "     , 分類.発注分類CD"
	xSql = xSql & "     , 分類.規定値ﾌﾗｸﾞ"
	xSql = xSql & "     , '発注分類名' = CASE WHEN 分類.業店判断ﾌﾗｸﾞ = 0 THEN '(業態)' + M_業態発注分類.発注分類名称"
	xSql = xSql & "                           WHEN 分類.業店判断ﾌﾗｸﾞ = 1 THEN M_発注分類.発注分類名称"
	xSql = xSql & "                           ELSE '' END"
	xSql = xSql & "     , 分類.業店判断ﾌﾗｸﾞ"
	xSql = xSql & "  FROM (SELECT M_発注分類選択.企業CD"
	xSql = xSql & "             , M_発注分類選択.店舗CD"
	xSql = xSql & "             , M_発注分類選択.仕入先CD"
	xSql = xSql & "             , M_発注分類選択.発注分類CD"
	xSql = xSql & "             , M_発注分類選択.業店判断ﾌﾗｸﾞ"
	xSql = xSql & "             , M_発注分類選択.規定値ﾌﾗｸﾞ"
	xSql = xSql & "             , M_店舗.業態CD"
	xSql = xSql & "          FROM M_発注分類選択"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_店舗"
	xSql = xSql & "            ON M_発注分類選択.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND M_発注分類選択.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "       ) AS 分類"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_発注分類"
	xSql = xSql & "    ON 分類.企業CD = M_発注分類.企業CD"
	xSql = xSql & "   AND 分類.店舗CD = M_発注分類.店舗CD"
	xSql = xSql & "   AND 分類.発注分類CD = M_発注分類.発注分類CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_業態発注分類"
	xSql = xSql & "    ON 分類.企業CD = M_業態発注分類.企業CD"
	xSql = xSql & "   AND 分類.業態CD = M_業態発注分類.業態CD"
	xSql = xSql & "   AND 分類.発注分類CD = M_業態発注分類.発注分類CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗仕入先選択"
	xSql = xSql & "    ON 分類.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND 分類.店舗CD = M_店舗仕入先選択.店舗CD"
	xSql = xSql & "   AND 分類.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " WHERE 分類.企業CD = " & xKigyoCode
	xSql = xSql & "   AND 分類.店舗CD = " & xTenpoCode
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8)"
	xSql = xSql & "     , 分類.業店判断ﾌﾗｸﾞ DESC"
	xSql = xSql & "     , 分類.発注分類CD"
	xResult = cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetComboData_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			ReDim xTempTbl(0,0)
			xTempTbl(0,0) = "データ無し"
	End Select
	
	'発注分類配列を設定
	xCnt = -1
	for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
		'現仕入先が発注分類指定がないか検索
		xFlg = false
		'選択なしを設定
		if cint(agintHBunruiDispKbn)=0 then
			xCnt = xCnt + 1
			redim preserve agstrHBunruiTbl_Combo(3,xCnt)
			agstrComboFlg = SQL_SUCCESS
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
							agstrComboFlg = SQL_SUCCESS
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
				agstrComboFlg = SQL_SUCCESS
				agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
				agstrHBunruiTbl_Combo(1,xCnt) = agstrHBunruiTbl_Hyoji(1,k)		'発注分類CD
				agstrHBunruiTbl_Combo(2,xCnt) = agstrHBunruiTbl_Hyoji(0,k)		'発注分類名
				if cstr(agstrHBunruiCd) = cstr(agstrHBunruiTbl_Hyoji(1,k)) then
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
	afGetComboData_Common = True
	
End Function
%>


<%
Function afGetDaiBunrui_Common(xKigyoCode)
'************************************************************************
'*  関数名		: Function afGetDaiBunrui_Common() 
'*  版数		: 001
'*  機能概要	: 検索条件の大分類データ取得
'*  引数		: xKigyoCode : 企業コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xSql
	Dim xTemp

	afGetDaiBunrui_Common = False
	
	xSql = ""
	xSql = xSql & "SELECT 大分類名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCode
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, agstrDaibunruiDataTbl_Hyoji, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDaiBunrui_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			ReDim agstrDaibunruiDataTbl_Hyoji(1, 0)
			agstrDaibunruiDataTbl_Hyoji(1, 0) = "データ無し"
	End Select
	
	'正常終了
	afGetDaiBunrui_Common = True
	
End Function
%>


<%
'************************************************************************
'                          明細画面向け共通処理
'************************************************************************
%>


<%
Sub asSetGrobalNumber_Common(xFhase)
'************************************************************************
'*  関数名		: Sub asSetGrobalNumber_Common() 
'*  版数		: 001
'*  機能概要	: グローバル変数に初期値をセット
'*  引数		: xFhase : フェーズ
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*  			: Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*            　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	
	'▽ 初期化
	agintError = 0		'エラーコード(初期化)
	agintJissekiFlg = 1	'前週実績表示区分
	Select Case CInt(xFhase)
		Case G_CON_PHASE_SHIIRE
			agstrfrmName = "meisai_shiire.asp"
		Case G_CON_PHASE_NOUHIN
			agstrfrmName = "meisai_nouhin.asp"
		Case G_CON_PHASE_SYOKUZAI
			agstrfrmName = "meisai_syoku.asp"
	End Select
	
	'▽ 引継情報取得
	aglngUserCd      = Session("LogonId")		'ログオンID
	aglngKigyoCd     = Session("wk_ComCD")		'企業CD
	aglngTenpoCd     = Request("hidTenpoCd")		'店舗CD
	aglngBumonCd     = Request("hidBumonCd")		'部門CD
	agintHyojiKensu  = Request("selKensu")		'1ページの最大表示件数
	aglngRecNum      = Request("hidRecNum")		'ページのレコードナンバー
	agstrHacchuDay   = Request("hidHacchuDay")	'発注日
	agstrWkTime      = Request("hidWkTime")		'ワークファイル登録用作成日時
	agHJyokyoWkTime  = Request("hidHJyokyoWkTime")
	agstrTanaoroshiDay = Request("hidTanaoroshiBi")
	
	agstrWkID        = SESSION.SessionID			'SESSIONID
	agDispPhase      = Request("hidDispPhase")	'フェーズ
	aglngKamokuCd    = Request("hidKamokuCd")	'科目CD
	aglngSelPage     = Request("hidSelPage")
	If aglngSelPage  = "" Then
		aglngSelPage = 1
	End If
	Select Case CInt(xFhase)
		Case G_CON_PHASE_SHIIRE
			apstrDispBaseDay = Request("hidBaseDay")	'表示基点日
		Case G_CON_PHASE_NOUHIN
			agstrNouhinDay  = Request("hidNouhinDay")	'納品日
			apstrNouhinKbn  = Request("hidNouhinKbn")	'納品区分(0:通常, 1:当日)
			apstrHaisoCd    = Request("hidHaisoPtn")	'配送ﾊﾟﾀｰﾝCD
			agstrTitleHyojiFlg = (Request("hidTitleHyoujiFlg") = "True")
		Case G_CON_PHASE_SYOKUZAI
			agstrVirtualDay = Request("hidHacchuDay")	'発注日
	End Select
	
	'▽ 検索条件
	agstrHBunruiCd = 0									'発注分類CD
	If CStr(Request("selHBunrui")) <> "NOSELECT" Then	
		agstrHBunruiCd = Request("selHBunrui")			
	End If
	agstrShiireCd = Right(Request("selShiiresaki"), 8)	'仕入先CDまたは配送部門CD
	If left(agstrShiireCd,1) = "h" then
		'配送部門CDが検索条件
		agstrHaisoKbn = "1"
		agstrShiireCd = Right(agstrShiireCd, Len(agstrShiireCd)-1)
	Else
		'仕入先CDが検索条件
		agstrHaisoKbn = "0"
		agstrShiireCd = CCur(agstrShiireCd)
	End If
	aglngDaibunruiCd = Request("selDaibunrui")			'大分類CD
	agstrSyokuzaiName = Request("txtSyokuzaiName")		'(企業)食材名称
	if agstrSyokuzaiName <> "" then
		agstrSyokuzaiKana = cfConvertToHanKana(agstrSyokuzaiName)
	else
		agstrSyokuzaiKana = ""
	end if	
	
	'▽ 表示条件
	agintAutokbn     = request("hidJkbn")			'自動発注区分取得
	agstrZensyuRiyou = Request("hidZensyuRiyou")	'前週実績使用選択フラグ
	agstrChkTime     = Request("hidChkTime")		'更新チェック時間
	If agstrChkTime = "" Or Isnull(agstrChkTime) Then
		agstrChkTime = cfSetDatetime()
	End If
	
End Sub
%>

<%
Function afWkKoushin_Common(xWkID, xWkTime, xBumonCode)
'************************************************************************
'*  関数名		: Function afWkKoushin_Common() 
'*  版数		: 001
'*  機能概要	: ワークテーブルを更新
'*  引数		: xWkID      : ワーク作成ID
'*				: xWkTime    : ワーク作成日時
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2003/11/12 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xIdx
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xKingaku	'発注金額
	Dim xFoodCd		'食材CD
	Dim xNouhinDate	'納品日
	Dim xSql		'SQL
	Dim xCnt 

On Error Resume Next

	afWkKoushin_Common = False
	
	'更新データ数取得
	xKensu = Request("hidKensu")
	If xKensu = "" Then
		afWkKoushin_Common = True
		Exit Function
	End If
	
	'トランザクション開始
	objConn.BeginTrans
	
	For xIdx = 0 To CInt(xKensu) - 1
		'食材CD
		xFoodCd = Request("hidSyokuzaiCd" & xIdx)
		'納品日
		xNouhinDate = Request("hidNouhinbi" & xIdx)
		'発注量
		xSuryo = Request("txtHacchuryo" & xIdx)
		If xSuryo = "" Or Isnull(xSuryo) Then
			xSuryo = 0
		End If
		'発注金額
		xKingaku = Request("hidKingaku" & xIdx)
		If xKingaku = "" Or Isnull(xKingaku) Then
			xKingaku = 0
		End If
		
		xSql = ""
		xSql = xSql & "UPDATE WH_発注入力更新"
		xSql = xSql & "   SET 発注量 = " & xSuryo
		xSql = xSql & "     , 金額 = " & xKingaku
		xSql = xSql & " WHERE SESSIONID = '" & xWkID & "'"
		xSql = xSql & "   AND 作成日時  = '" & xWkTime & "'"
		xSql = xSql & "   AND 部門CD    = " & xBumonCode
		xSql = xSql & "   AND 食材CD    = '" & xFoodCd & "'"
		xSql = xSql & "   AND 納品日    = '" & xNouhinDate & "'"
		xSql = xSql & "   AND (   発注量 <> " & xSuryo 
		xSql = xSql & "        OR 金額 <> " & xKingaku
		xSql = xSql & "       )"
		xCnt=0
		'SQL実行
		objConn.execute xSql,xCnt
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afWkKoushin_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			'ロールバック
			objConn.RollbackTrans
			agintError = 97
			Exit Function
		End If
		If xCnt > 0 Then
			'更新有り
			agstrTitleHyojiFlg = False
		End If
	Next
	
	'コミット
	objConn.CommitTrans
	
	'正常終了
	afWkKoushin_Common = True
	
End Function


Function afJidouKeisanHanei(xWkID, xWkTime, xBumonCode)
'************************************************************************
'*  関数名		: Function afJidouKeisanHanei() 
'*  版数		: 001
'*  機能概要	: 自動計算反映
'*  引数		: xWkID      : ワーク作成ID
'*				: xWkTime    : ワーク作成日時
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: Rev 12.2.25 新規作成 by tamura
'************************************************************************
	Dim xIdx
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xKingaku	'発注金額
	Dim xFoodCd		'食材CD
	Dim xNouhinDate	'納品日
	Dim xSql		'SQL
	Dim xCnt 

On Error Resume Next

	afJidouKeisanHanei = False
	
	'トランザクション開始
	objConn.BeginTrans
	

	xSql = ""
	xSql = xSql & "UPDATE WH_発注入力更新"
	xSql = xSql & "   SET 発注量=ROUND(ROUND(IsNull(自動計算区分,0)/入数+0.49,0),0) "
	xSql = xSql & "     , 金額=ROUND((ROUND(ROUND(IsNull(自動計算区分,0)/入数+0.49,0),0))*入数*単価+0.49,0) "
	xSql = xSql & " WHERE SESSIONID = '" & xWkID & "'"
	xSql = xSql & "   AND 作成日時  = '" & xWkTime & "'"
	xSql = xSql & "   AND 部門CD    = " & xBumonCode
	xSql = xSql & "   AND ISNULL(自動計算区分,0) > 0 "
	xSql = xSql & "   AND 発注量 = 0 "
	xCnt=0
	'SQL実行
	objConn.execute xSql,xCnt
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afJidouKeisanHanei(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
		'ロールバック
		objConn.RollbackTrans
		agintError = 97
		Exit Function
	End If
	If xCnt > 0 Then
		'更新有り
		agstrTitleHyojiFlg = False
	End If
	
	'コミット
	objConn.CommitTrans
	
	'正常終了
	afJidouKeisanHanei = True
	
End Function

Function afWkKoushin_ZenBumon(xWkID, xWkTime)
'************************************************************************
'*  関数名		: Function afWkKoushin_ZenBumon() 
'*  機能概要	: ワークテーブルを更新(全部門入力用)
'*  引数		: xWkID      : ワーク作成ID
'*				: xWkTime    : ワーク作成日時
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		: afWkKoushin_Common()を流用
'*  更新履歴	: Rev 11.10.7 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'************************************************************************
	Dim xIdx
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xKingaku	'発注金額
	Dim xFoodCd		'食材CD
	Dim xNouhinDate	'納品日
	Dim xSql		'SQL
	Dim xCnt
	Dim xArrBumonCD	'全部門コード配列
	Dim xIdxBumon
	Dim xTanka		'単価

On Error Resume Next

	afWkKoushin_ZenBumon = False
	
	'更新データ数取得
	xKensu = Request("hidKensu")
	If xKensu = "" Then
		afWkKoushin_ZenBumon = True
		Exit Function
	End If
	
	'トランザクション開始
	objConn.BeginTrans
	
	'全部門コード取得
	xArrBumonCD = Split(Request("hidZenBumonCD"),",")
	
	For xIdx = 0 To CInt(xKensu) - 1
		'食材CD
		xFoodCd = Request("hidSyokuzaiCd" & xIdx)
		'納品日
		xNouhinDate = Request("hidNouhinbi" & xIdx)
		'単価
		xTanka = Request("hidTanka" & xIdx)
		If xTanka = "" Or Isnull(xTanka) Then
			xTanka = 0
		End If

		'全部門分繰返し		
		For xIdxBumon = 0 To Ubound(xArrBumonCD)
			'発注量
			xSuryo = Request("txtHacchuryo" & xIdx & "[" & xIdxBumon & "]")
			If xSuryo = "" Or Isnull(xSuryo) Then
				xSuryo = 0
			End If
			'発注金額
			xKingaku = xSuryo * xTanka
		
			xSql = ""
			xSql = xSql & "UPDATE WH_発注入力更新"
			xSql = xSql & "   SET 発注量 = " & xSuryo
			xSql = xSql & "     , 金額 = " & xKingaku
			xSql = xSql & " WHERE SESSIONID = '" & xWkID & "'"
			xSql = xSql & "   AND 作成日時  = '" & xWkTime & "'"
			xSql = xSql & "   AND 部門CD    = " & xArrBumonCD(xIdxBumon)
			xSql = xSql & "   AND 食材CD    = '" & xFoodCd & "'"
			xSql = xSql & "   AND 納品日    = '" & xNouhinDate & "'"
			xSql = xSql & "   AND (   発注量 <> " & xSuryo 
			xSql = xSql & "        OR 金額 <> " & xKingaku
			xSql = xSql & "       )"
			xCnt=0
			'SQL実行
			objConn.execute xSql,xCnt
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afWkKoushin_ZenBumon(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
				'ロールバック
				objConn.RollbackTrans
				agintError = 97
				Exit Function
			End If
			If xCnt > 0 Then
				'更新有り
				agstrTitleHyojiFlg = False
			End If
		Next
	Next
	
	'コミット
	objConn.CommitTrans
	
	'正常終了
	afWkKoushin_ZenBumon = True
	
End Function
%>

<%
Function afChkHacchuDay_Common(xHacchuDay)
'************************************************************************
'*  関数名		: Function afChkHacchuDay_Common() 
'*  版数		: 001
'*  機能概要	: 入力発注日が現在日以上かチェック
'*  引数		: xHacchuDay : 発注日
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2001/03/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xSql
	Dim xTemp
	
	afChkHacchuDay_Common = False
	
	'M_ｺﾝﾄﾛｰﾙから発注日切替時間取得
	xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_DATA_NONE,SQL_NG
			Call csOutputLogTxt(err.number, "afChkHacchuDay_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
		Case SQL_SUCCESS
			agstrKirikaeTime = CStr(xTemp)
	End Select
	
	'現在日設定(haisocommon.aspのagstrTodayに値をセット)
	agstrToday = cfSetDatetime()
	If CStr(agstrKirikaeTime) >= CStr(mid(agstrToday,12,5)) Then
		'システム日付－1
		agstrToday = left(dateadd("d",-1,agstrToday),10)
	Else
		'システム日付
		agstrToday = left(agstrToday,10)
	End If
	'入力した発注日と現在日が同日かチェック
	If CDate(xHacchuDay) < CDate(agstrToday) Then
		agintError = 9
		Exit Function
	End If
	
	'正常終了
	afChkHacchuDay_Common = True
	
End Function
%>

<%
Function afDataGet()
'************************************************************************
'*  関数名      : Function afDataGet() 
'*  機能概要    : 食材データを取得
'*  引数        : 無し
'*  戻り値      : SQL_NG:SQLエラー、SQL_DATA_NONE:データなし、SQL_SUCCESS:成功
'*  備考        :
'*  更新履歴    : 2003/11/14 Ver 3.11.14 レスポンス改善版sql  by 山村
'*              : 2004/02/13 Ver 002 操作監視履歴作成処理追加  by toho大森
'*              : Rev 11.10.17 取得元ビューをVM_企業店舗食材→VM_店舗使用食材単価一覧に変更 by 田坂
'*              : Rev 12.1.31 食材の取扱終了日が正しく判別されないバグ修正 by 鈴木
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	
	'操作監視履歴作成処理－検索実行時にログ作成
	agResWKTime = Format(NOW,"yyyy/mm/dd") &" "& Format(NOW,"hh:nn:ss")
	Call cfSrchWriteLog(false,agResWKTime)
	
	'操作ログ出力(検索開始時)
	Call asPutUserActionLog_Search_Start(Request("hidZumiKensaku"), agintHyojiKensu, agstrHBunruiCd, agstrShiireCd, agstrHaisoKbn, aglngDaibunruiCd, agstrSyokuzaiName)
	
    'VM_店舗使用食材単価一覧データを表示
	xSql = ""
	xSql = xSql & "SELECT TBL食材.企業食材CD"
	xSql = xSql & "     , TBL食材.企業食材名称"
	xSql = xSql & "     , TBL食材.大分類CD"
	xSql = xSql & "     , M_大分類.大分類名称"
	xSql = xSql & "     , TBL食材.中分類CD"
	xSql = xSql & "     , CASE WHEN TBL食材.配送部門CD = " & aglngTenpoCd
	xSql = xSql & "            THEN 0 "
	xSql = xSql & "            ELSE TBL食材.配送部門CD "
	xSql = xSql & "        END "
	xSql = xSql & "     , ISNULL(M_配送.配送名称, '')"
    xSql = xSql & "     , 0"
    If agstrHBunruiCd <> "0" Then
		xSql = xSql & "     , WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
    Else
		xSql = xSql & "     , 0"
    End If
	xSql = xSql & "     , CASE WHEN CASE WHEN TBL食材.配送部門CD = " & aglngTenpoCd
	xSql = xSql & "                      THEN 0"
	xSql = xSql & "                      ELSE TBL食材.配送部門CD"
	xSql = xSql & "                  END = 0"
	xSql = xSql & "            THEN 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "            ELSE 本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "        END "
	xSql = xSql & "     , ISNULL(CONVERT(VARCHAR, TBL食材.仕入先CD), '999999999')"
	xSql = xSql & "     , TBL食材.規格"
	xSql = xSql & "     , TBL食材.発注入数"
	xSql = xSql & "     , M_単位_発注.単位名称"
	xSql = xSql & "     , M_単位.単位名称"
	xSql = xSql & "     , TBL食材.取扱開始日"
	xSql = xSql & "     , TBL食材.取扱終了日"
	xSql = xSql & "     , TBL食材.開始日"
	xSql = xSql & "     , TBL食材.終了日"
	xSql = xSql & "     , TBL食材.本部売価 本部旧売価"
	xSql = xSql & "     , TBL食材.店舗売価 店舗旧売価"
	'振替情報
	xSql = xSql & "     , TBL食材.本部入数"
	xSql = xSql & "     , M_単位_本部.単位名称"
	xSql = xSql & "     , M_単価単位_本部.単位名称"
	xSql = xSql & "     , TBL食材.新振替単価開始日"
	xSql = xSql & "     , TBL食材.振替単価"
	xSql = xSql & "     , TBL食材.振替単価適用区分"
	xSql = xSql & "     , TBL食材.振替単価 新振替単価"
	xSql = xSql & "     , TBL食材.振替単価適用区分 新振替単価適用区分"
	'半製品情報
	xSql = xSql & "     , TBL食材.半製品区分"
	xSql = xSql & "     , TBL食材.半製品原価"
	'科目CD
	xSql = xSql & "     , M_大分類.科目CD"
	'配送パターンCD
	xSql = xSql & "     , NULL"
	'食材ｶﾅ名
	xSql = xSql & "     , TBL食材.企業食材ｶﾅ名称"
	xSql = xSql & "  FROM VM_店舗使用食材単価一覧 TBL食材"
	If agstrHBunruiCd <> "0" Then
		'発注分類CDによる絞込み
        If Left(agstrHBunruiCd, 1) = "G" Then
			'業態発注分類
            xSql = xSql & " INNER JOIN"
            xSql = xSql & "       (SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
            xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD"
            xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
            xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
            xSql = xSql & "             , 店舗.店舗CD"
            xSql = xSql & "          FROM (SELECT 企業CD,店舗CD,業態CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
            xSql = xSql & "          LEFT JOIN"
            xSql = xSql & "               M_業態ｵｰﾀﾞﾌﾞｯｸ"
            xSql = xSql & "            ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD"
            xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"
            xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(agstrHBunruiCd, Len(agstrHBunruiCd) - 1)
            xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "    ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xSql = xSql & "   AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xSql = xSql & "   AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(agstrHBunruiCd, Len(agstrHBunruiCd) - 1)
        Else
			'発注分類(店舗)
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_ｵｰﾀﾞﾌﾞｯｸ WK_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "    ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xSql = xSql & "   AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xSql = xSql & "   AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & agstrHBunruiCd
        End If
    End If
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_大分類 "
	xSql = xSql & "    ON TBL食材.大分類CD = M_大分類.大分類CD "
	xSql = xSql & "   AND TBL食材.企業CD = M_大分類.企業CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 "
	xSql = xSql & "    ON M_単位.単位CD = TBL食材.単価単位 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 AS M_単位_発注 "
	xSql = xSql & "    ON M_単位_発注.単位CD = TBL食材.発注単位 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 AS M_単位_本部 "
	xSql = xSql & "    ON M_単位_本部.単位CD = TBL食材.本部発注単位 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 AS M_単価単位_本部 "
	xSql = xSql & "    ON M_単価単位_本部.単位CD = TBL食材.本部在庫単位 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , '(本部)' + 店舗名称 AS 配送名称 "
	xSql = xSql & "          FROM M_店舗 "
	xSql = xSql & "         WHERE 店舗区分 = 2 "
	xSql = xSql & "           AND 企業CD = " & aglngKigyoCd
	xSql = xSql & "       ) AS M_配送 "
	xSql = xSql & "    ON TBL食材.企業CD = M_配送.企業CD "
	xSql = xSql & "   AND TBL食材.配送部門CD = M_配送.店舗CD "
	xSql = xSql & " WHERE TBL食材.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND TBL食材.店舗CD = " & aglngTenpoCd
	if aglngDaibunruiCd <> "0" Then
		xSql = xSql & "   AND M_大分類.大分類CD = " & aglngDaibunruiCd
	End If
    xSql = xSql & "   AND TBL食材.企業食材CD NOT IN ("
    xSql = xSql & " SELECT 食材CD FROM WH_発注入力更新 WHERE SESSIONID ='" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "'"
    xSql = xSql & "        AND (指定科目CD=" & aglngKamokuCd & " OR (科目CD=" & aglngKamokuCd & " AND 指定科目CD=0))"
    If agstrfrmName <> "meisai_syoku.asp" Then
        If agstrHaisoKbn = "1" Then
            xSql = xSql & " AND 配送部門CD = " & agstrShiireCd
        Else
            xSql = xSql & " AND 仕入先CD=" & agstrShiireCd
        End If
    End If
    xSql = xSql & ")"
    If agstrHaisoKbn = "1" Then
        xSql = xSql & "   AND TBL食材.配送部門CD = " & agstrShiireCd & " "
    Else
		'条件が仕入先CD
        If agstrShiireCd <> "0" Then
            xSql = xSql & "   AND (TBL食材.仕入先CD = " & agstrShiireCd & ") "
            xSql = xSql & "   AND (TBL食材.配送部門CD = 0 OR TBL食材.配送部門CD=" & aglngTenpoCd & ")"
        End If
    End If
    '食材名
    If (Not IsNull(agstrSyokuzaiName)) And agstrSyokuzaiName <> "" Then
		xSql = xSql & "           AND (TBL食材.企業食材名称 like '%" & Trim(agstrSyokuzaiName) & "%' OR TBL食材.企業食材ｶﾅ名称 like '%" & Trim(agstrSyokuzaiKana) & "%') "
	End If
	
	'Call csOutputLogTxt(err.number, "afDataGet(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Debug", SESSION("PROCID"))
	
	'SQLを実行し、取得データをhaisocommon.aspのagstrMeisaiTblにセット
    afDataGet = cfMkArraySearchData(xSql, xTemp, agstrMeisaiTbl, False)
	
End Function
%>

<%
Function afGetHachuData()
'************************************************************************
'*  関数名　　: afGetHachuData() 
'*  版数　　　: 001
'*  機能概要　: 発注,実績データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/11/12 Ver 001 版数を001とする  by 山村
'*          　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'*            : Rev 13.5.7  適正在庫自動発注バグ修正(適正在庫数判断)  by tamura
'************************************************************************
	Dim xSql			'SQL
	Dim xTemp			'Temp
	Dim xAryTemp()		'Temp
	Dim xAryYosokuZen()	'発注前日～ー７日(予算/予測)
	Dim xAryYosokuKon()	'発注日～＋６日(予算/予測)
	Dim xShienFlg		'発注支援数量(前週実績,自動発注)表示ﾌﾗｸﾞ
	Dim xKakeritu		'掛率


on error resume next

	afGetHachuData = false
	
	if cstr(agstrZensyuRiyou)="1" or cstr(agintAutokbn)<>"0" then
	'発注支援表示判定(発注量部)
		xSql = " SELECT TOP 1 * FROM (SELECT * FROM WH_発注入力更新 "
		xSql = xSql & "			 WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "			   AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "            AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
		xSql = xSql & "	) AS WH_発注入力更新"
		xSql = xSql & " INNER JOIN (SELECT 部門CD,企業食材CD,納品日,ID,発注数量,発注金額,科目CD FROM H_発注F "
		xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
		xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
		xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
		xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
		xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
		xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"

		select case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		case SQL_SUCCESS
			xShienFlg=false
			agstrTitleHyojiFlg=false
		case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			exit function
		case else
			agstrTitleHyojiFlg=true
			xShienFlg=true
		end select
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	if cstr(agstrZensyuRiyou)="1" then	'前週実績表示有り
	'掛率取得(伸率を前週実績に掛ける)
		xKakeritu = 1	'初期化
		select case cstr(agintAutokbn)	'自動発注区分
		case "1"
		'予測タイプ
			xSql = "SELECT COUNT(予測売上額),SUM(予測売上額) "
			xSql = xSql & "FROM H_日別売上予測F "
			xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
			xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
			xSql = xSql & "AND 対象日 >= '" & Format(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "AND 対象日 <= '" & Format(Dateadd("d",-1,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "GROUP BY 企業CD,店舗CD"
			select case cfMkArraySearchData(xSql,xTemp,xAryYosokuZen,false)
			case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				if cstr(xAryYosokuZen(0,0))="7" then	'予測が７日分ある場合
					xSql = "SELECT COUNT(予測売上額),SUM(予測売上額) "
					xSql = xSql & "FROM H_日別売上予測F "
					xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
					xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
					xSql = xSql & "AND 対象日 >= '" & agstrHacchuDay & "' "
					xSql = xSql & "AND 対象日 <= '" & Format(Dateadd("d",6,agstrHacchuDay),"yyyy/mm/dd") & "' "
					xSql = xSql & "GROUP BY 企業CD,店舗CD"
					select case cfMkArraySearchData(xSql,xTemp,xAryYosokuKon,false)
					case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
						if cstr(xAryYosokuKon(0,0))="7" then	'予測が７日分ある場合
							if cstr(xAryYosokuKon(1,0))<>"0" then
								xKakeritu = ccur(xAryYosokuKon(1,0))/ccur(xAryYosokuZen(1,0))
							end if
						end if	
					case SQL_DATA_NONE
					case else
						'エラー
						Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
						agintError = 97
						exit function
					end select
				end if
			case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				exit function
			end select
		case "2"
		'予算タイプ
			xSql = "SELECT count(金額),sum(金額) "
			xSql = xSql & "FROM A_日別売上予算F "
			xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
			xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
			xSql = xSql & "AND 売上日 >= '" & Format(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "AND 売上日 <= '" & Format(Dateadd("d",-1,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "GROUP BY 企業CD,店舗CD"
			select case cfMkArraySearchData(xSql,xTemp,xAryYosokuZen,false)
			case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				if cstr(xAryYosokuZen(0,0))="7" then	'予測が７日分ある場合
					xSql = "SELECT count(金額),sum(金額) "
					xSql = xSql & "FROM A_日別売上予算F "
					xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
					xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
					xSql = xSql & "AND 売上日 >= '" & agstrHacchuDay & "' "
					xSql = xSql & "AND 売上日 <= '" & Format(Dateadd("d",6,agstrHacchuDay),"yyyy/mm/dd") & "' "
					xSql = xSql & "GROUP BY 企業CD,店舗CD"
					select case cfMkArraySearchData(xSql,xTemp,xAryYosokuKon,false)
					case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
						if cstr(xAryYosokuKon(0,0))="7" then	'予測が７日分ある場合
							if cstr(xAryYosokuZen(1,0))<>"0" then
								xKakeritu = ccur(xAryYosokuKon(1,0))/ccur(xAryYosokuZen(1,0))
							end if
						end if	
					case SQL_NG
						'エラー
						Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
						agintError = 97
						exit function
					end select
				end if
			case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				exit function
			end select
		end select
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = " UPDATE WH_発注入力更新 SET"
	xSql = xSql & " 発注済数量=ISNULL(WK_発注済量.発注数量,0)"

	if xShienFlg=true And (CStr(Request("hidZumiKensaku")) <> "2") then
	'支援有り
		if cstr(agstrZensyuRiyou)="1" then
			xSql = xSql & ",発注量=ROUND(ROUND(IsNull(WK_前週実績.前週実績,0)/入数+0.49,0)*" & xKakeritu & ",0)"
			xSql = xSql & ",金額=ROUND((ROUND(ROUND(IsNull(WK_前週実績.前週実績,0)/入数+0.49,0)*" & xKakeritu & ",0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
		elseif aglngKamokuCd="0" then
			'xSql = xSql & ",発注量=ROUND(ROUND(IsNull(WK_自動発注.発注予定数,0)/入数+0.49,0),0)"
			'xSql = xSql & ",金額=ROUND((ROUND(ROUND(IsNull(WK_自動発注.発注予定数,0)/入数+0.49,0),0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
		end if
	else
	'支援無しまたは更新済検索押下時
		xSql = xSql & ",発注量=IsNull(WK_発注量.発注数量,0)"
		xSql = xSql & ",金額=ROUND((IsNull(WK_発注量.発注数量,0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
	end if
	xSql = xSql & ",前回実績=WK_前回発注量.前回発注数量"
	xSql = xSql & ",前回発注日=WK_前回発注量.前回発注日"
'	if cstr(agintJissekiFlg)="1" then
	'前週実績表示有
		xSql = xSql & ",前週実績=IsNull(ROUND(WK_前週実績.前週実績/入数+0.49,0),NULL)"
'	end if
	if Request("hidMenuHyoji")="1" then
	'ﾒﾆｭｰ分表示有
		xSql = xSql & ",ﾒﾆｭｰ分=WK_ﾒﾆｭｰ予測.ﾒﾆｭｰ食材数量"
	end if
	
	if cstr(agintAutokbn)<>"0" then
	'自動発注
		xSql = xSql & ",自動計算区分=convert(varchar,convert(numeric,(CASE WHEN 自動発注方法TBL.発注方法 = 3 THEN (CASE WHEN 自動発注方法TBL.発注点 >= round(自動発注方法TBL.棚卸数,0) THEN 自動発注方法TBL.適正在庫数 - round(自動発注方法TBL.棚卸数,0) ELSE 0 END) ELSE (CASE WHEN 自動発注方法TBL.発注方法 = 4 THEN (CASE WHEN 自動発注方法TBL.発注点 >= round(自動発注方法TBL.棚卸数,0) THEN 自動発注方法TBL.定量数 ELSE 0 END) ELSE 0 END)END)))"
		xSql = xSql & ",在庫数=convert(varchar,convert(numeric,自動発注方法TBL.棚卸数))"	'小数第一四捨五入
		xSql = xSql & ",発注方法=convert(varchar,自動発注方法TBL.発注方法)"		
		xSql = xSql & ",発注点=convert(varchar,convert(numeric,自動発注方法TBL.発注点))"
		xSql = xSql & ",適正在庫=convert(varchar,convert(numeric,自動発注方法TBL.適正在庫数))"
		xSql = xSql & ",定量数=convert(varchar,convert(numeric,自動発注方法TBL.定量数))"
	end if
	xSql = xSql & ",ID=IsNull(CONVERT(VARCHAR,WK_発注量.ID),'NEW')"
	xSql = xSql & ",摘要区分=IsNull(WK_摘要管理.摘要区分,0)"
	xSql = xSql & ",摘要CD=IsNull(WK_摘要.摘要CD,0)"
	xSql = xSql & ",摘要名称=IsNull(WK_摘要.摘要名称,'')"
	xSql = xSql & ",摘要文言=IsNull(WK_摘要.摘要文言,'')"
	xSql = xSql & " FROM WH_発注入力更新 "
	'発注量(入力済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"
	'発注済量(締済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,SUM(発注数量) AS 発注数量 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & " GROUP BY 部門CD,科目CD,企業食材CD,納品日) AS WK_発注済量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注済量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注済量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注済量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注済量.科目CD"
	'前回実績
	xSql = xSql & " LEFT JOIN " 
	xSql = xSql & "	(SELECT 発注日 AS 前回発注日,SUM(発注数量) AS 前回発注数量,WK_最終発注量.企業食材CD,部門CD,科目CD"
	xSql = xSql & "	FROM (SELECT * FROM H_発注F"
	xSql = xSql & "		  WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "		    AND 店舗CD = " & aglngTenpoCd
	xSql = xSql & "	        AND 部門CD = " & aglngBumonCd
	xSql = xSql & "	        AND H_発注F.発注締ﾌﾗｸﾞ = 1) AS WK_最終発注量"
	xSql = xSql & "	INNER JOIN "
	xSql = xSql & "	(SELECT 企業食材CD,MAX(発注日) AS 前回日 "
	xSql = xSql & "	 FROM H_発注F "
	xSql = xSql & "	 WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "	   AND 店舗CD = " & aglngTenpoCd
	xSql = xSql & "	   AND 部門CD = " & aglngBumonCd
	xSql = xSql & "	   AND H_発注F.発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & "	 GROUP BY 企業食材CD) AS WK_最終発注日 ON"
	xSql = xSql & "	WK_最終発注量.企業食材CD = WK_最終発注日.企業食材CD AND WK_最終発注量.発注日 = WK_最終発注日.前回日 " 
	xSql = xSql & "	GROUP BY 部門CD,WK_最終発注量.企業食材CD,発注日,科目CD) AS WK_前回発注量 "
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_前回発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_前回発注量.科目CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_前回発注量.企業食材CD"

	'if cstr(agintJissekiFlg)="1" then
	'前週実績表示有
		xSql = xSql & " LEFT JOIN (SELECT 部門CD,企業食材CD,仕入日,SUM(case when 伝票区分=1 then -仕入数量 else 仕入数量 end) AS 前週実績,科目CD FROM "
		xSql = xSql & "		 (SELECT * FROM S_仕入伝票HF "
		xSql = xSql & "		  WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		    AND 店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		    AND 部門CD = " & aglngBumonCd 
		xSql = xSql & "		    AND 伝票区分 <> 2 " 
		xSql = xSql & "		    AND 仕入日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "') AS 伝票HF"
		xSql = xSql & "		  LEFT JOIN S_仕入伝票MF ON 伝票HF.企業CD = S_仕入伝票MF.企業CD AND 伝票HF.企業伝票番号= S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "	     GROUP BY 部門CD,企業食材CD,仕入日,科目CD"
		xSql = xSql & "      UNION SELECT 部門CD,企業食材CD,振替日,数量,科目CD FROM "
		xSql = xSql & "           (SELECT 振替先部門CD 部門CD,企業食材CD,振替日,SUM(振替数量) 数量,科目CD FROM G_振替F"
		xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "              AND 振替先店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		         AND 振替先部門CD = " & aglngBumonCd 
		xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "            GROUP BY 振替先部門CD,企業食材CD,振替日,科目CD"
		xSql = xSql & "            UNION SELECT 振替元部門CD 部門CD,企業食材CD,振替日,-SUM(振替数量) 数量,科目CD FROM G_振替F"
		xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "              AND 振替元店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		         AND 振替元部門CD = " & aglngBumonCd 
		xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "            GROUP BY 振替元部門CD,企業食材CD,振替日,科目CD) WK_振替実績"
		xSql = xSql & "      ) AS WK_前週実績"
		xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_前週実績.部門CD"
		xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_前週実績.企業食材CD"
		xSql = xSql & "  AND CASE WHEN WH_発注入力更新.指定科目CD=0 THEN WH_発注入力更新.科目CD ELSE WH_発注入力更新.指定科目CD END = WK_前週実績.科目CD"
		xSql = xSql & "  AND WH_発注入力更新.納品日 = Replace(left(CONVERT(varchar,DATEADD(d,7,WK_前週実績.仕入日),120),10),'-','/')"
	'end if
	if Request("hidMenuHyoji")="1" then
	'ﾒﾆｭｰ分表示有
		xSql = xSql & " LEFT JOIN (SELECT 納品日,企業食材CD,訂正数量 AS ﾒﾆｭｰ食材数量,科目CD FROM H_ﾒﾆｭｰ予測訂正F "
		xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		         AND 店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		         AND 納品日 >= '" & agstrHacchuDay & "') AS WK_ﾒﾆｭｰ予測"
		xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_ﾒﾆｭｰ予測.企業食材CD"
		xSql = xSql & "	AND WH_発注入力更新.納品日 = WK_ﾒﾆｭｰ予測.納品日"
		xSql = xSql & " AND WH_発注入力更新.指定科目CD = WK_ﾒﾆｭｰ予測.科目CD"
	end if
	if cstr(agintAutokbn)<>"0" then
	'自動発注
		xSql = xSql & "   LEFT JOIN ( "
		xSql = xSql & "  SELECT WH_発注入力更新.食材CD,納品日 "
		xSql = xSql & " ,(CASE WHEN M_食材管理設定_店舗.企業食材CD IS NOT NULL THEN M_食材管理設定_店舗.発注支援計算方法 "
		xSql = xSql & " 	ELSE "
		xSql = xSql & " 	(CASE WHEN M_食材管理設定_業態.企業食材CD IS NOT NULL THEN M_食材管理設定_業態.発注支援計算方法 "
		xSql = xSql & " 		ELSE "
		xSql = xSql & " 		(CASE WHEN M_食材管理設定_企業.企業食材CD IS NOT NULL THEN M_食材管理設定_企業.発注支援計算方法 "
		xSql = xSql & " 			ELSE -1  "
		xSql = xSql & " 		END) "
		xSql = xSql & " 	END) "
		xSql = xSql & " END) AS 発注方法 "
		xSql = xSql & " ,(CASE WHEN M_食材管理設定_店舗.企業食材CD IS NOT NULL THEN M_食材管理設定_店舗.発注点 "
		xSql = xSql & " 	ELSE "
		xSql = xSql & " 	(CASE WHEN M_食材管理設定_業態.企業食材CD IS NOT NULL THEN M_食材管理設定_業態.発注点 "
		xSql = xSql & " 		ELSE "
		xSql = xSql & " 		(CASE WHEN M_食材管理設定_企業.企業食材CD IS NOT NULL THEN M_食材管理設定_企業.発注点 "
		xSql = xSql & " 			ELSE 0  "
		xSql = xSql & " 		END) "
		xSql = xSql & " 	END) "
		xSql = xSql & " END) AS 発注点 "
		xSql = xSql & " ,(CASE WHEN M_食材管理設定_店舗.企業食材CD IS NOT NULL THEN M_食材管理設定_店舗.発注定量 "
		xSql = xSql & " 	ELSE "
		xSql = xSql & " 	(CASE WHEN M_食材管理設定_業態.企業食材CD IS NOT NULL THEN M_食材管理設定_業態.発注定量 "
		xSql = xSql & " 		ELSE "
		xSql = xSql & " 		(CASE WHEN M_食材管理設定_企業.企業食材CD IS NOT NULL THEN M_食材管理設定_企業.発注定量 "
		xSql = xSql & " 			ELSE 0  "
		xSql = xSql & " 		END) "
		xSql = xSql & " 	END) "
		xSql = xSql & " END) AS 定量数 "
		xSql = xSql & " ,(CASE WHEN M_食材管理設定_店舗.企業食材CD IS NOT NULL THEN M_食材管理設定_店舗.適正在庫数 "
		xSql = xSql & " 	ELSE "
		xSql = xSql & " 	(CASE WHEN M_食材管理設定_業態.企業食材CD IS NOT NULL THEN M_食材管理設定_業態.適正在庫数 "
		xSql = xSql & " 		ELSE "
		xSql = xSql & " 		(CASE WHEN M_食材管理設定_企業.企業食材CD IS NOT NULL THEN M_食材管理設定_企業.適正在庫数 "
		xSql = xSql & " 			ELSE 0  "
		xSql = xSql & " 		END) "
		xSql = xSql & " 	END) "
		xSql = xSql & " END) AS 適正在庫数 "
		xSql = xSql & " ,棚卸数 "
		xSql = xSql & "    FROM WH_発注入力更新 "
		'棚卸数
		xSql = xSql & " LEFT JOIN (SELECT 部門CD,企業食材CD,棚卸数 "
		xSql = xSql & " 			FROM G_棚卸F "
		xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "				 AND 店舗CD = " & aglngTenpoCd & " "
		xSql = xSql & "				 AND 年月日 = '" & agstrTanaoroshiDay & "') AS WK_自動発注"
		xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_自動発注.企業食材CD"
		xSql = xSql & "	 AND WH_発注入力更新.部門CD = WK_自動発注.部門CD"
		'企業設定 "
		xSql = xSql & "   LEFT JOIN ( "
		xSql = xSql & "  SELECT 企業食材CD,発注支援計算方法,発注点,適正在庫数,発注定量 "
		xSql = xSql & "    FROM M_食材管理設定 "
		xSql = xSql & "   WHERE 企業cd = " & aglngKigyoCd 
		xSql = xSql & "     AND 業態cd = 0 "
		xSql = xSql & "     AND 店舗cd = 0 "
		xSql = xSql & "     AND 部門cd = 0 ) M_食材管理設定_企業 "
		xSql = xSql & "     ON WH_発注入力更新.食材CD = M_食材管理設定_企業.企業食材CD "
		'業態設定 "
		xSql = xSql & "   LEFT JOIN ( "
		xSql = xSql & " 	SELECT 企業食材CD,発注支援計算方法,発注点,適正在庫数,発注定量     "
		xSql = xSql & " 	 FROM M_食材管理設定     "
		xSql = xSql & " 	 LEFT JOIN M_店舗 "
		xSql = xSql & " 	 ON M_食材管理設定.企業CD = M_店舗.企業CD "
		xSql = xSql & " 	 AND M_食材管理設定.業態CD = M_店舗.業態CD "
		xSql = xSql & " 	 WHERE M_食材管理設定.企業cd = " & aglngKigyoCd 
		xSql = xSql & " 	  AND M_店舗.店舗CD = " & aglngTenpoCd
		xSql = xSql & " 	  AND M_食材管理設定.店舗cd = 0  "
		xSql = xSql & " 	  AND M_食材管理設定.部門cd = 0  "
		xSql = xSql & "    ) M_食材管理設定_業態 "
		xSql = xSql & "     ON WH_発注入力更新.食材CD = M_食材管理設定_業態.企業食材CD "
		'店舗設定 "
		xSql = xSql & "   LEFT JOIN ( "
		xSql = xSql & "  SELECT 企業食材CD,発注支援計算方法,発注点,適正在庫数,発注定量 "
		xSql = xSql & "    FROM M_食材管理設定 "
		xSql = xSql & "   WHERE 企業cd = " & aglngKigyoCd 
		xSql = xSql & "     AND 業態cd = 0 "
		xSql = xSql & "     AND 店舗cd = " & aglngTenpoCd
		xSql = xSql & "     AND 部門cd = 0 ) M_食材管理設定_店舗 "
		xSql = xSql & "     ON WH_発注入力更新.食材CD = M_食材管理設定_店舗.企業食材CD "
		'部門設定 "
		xSql = xSql & "   LEFT JOIN ( "
		xSql = xSql & "  SELECT 企業食材CD,発注支援計算方法,発注点,適正在庫数,発注定量 "
		xSql = xSql & "    FROM M_食材管理設定 "
		xSql = xSql & "   WHERE 企業cd = " & aglngKigyoCd 
		xSql = xSql & "     AND 業態cd = 0 "
		xSql = xSql & "     AND 店舗cd <> 0 "
		if aglngBumonCd <> 0 then
			xSql = xSql & "     AND 部門cd = " & aglngBumonCd
		end if
		xSql = xSql & "     AND 部門cd <> 0) M_食材管理設定_部門 "
		xSql = xSql & "     ON WH_発注入力更新.食材CD = M_食材管理設定_部門.企業食材CD "
		
		xSql = xSql & " WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & " AND WH_発注入力更新.ID = 'NON'"
		'xSql = xSql & " AND WK_自動発注.企業食材CD IS NOT NULL "
		xSql = xSql & " ) AS 自動発注方法TBL "
		xSql = xSql & " ON WH_発注入力更新.食材CD = 自動発注方法TBL.食材CD"
		xSql = xSql & " AND WH_発注入力更新.納品日 = 自動発注方法TBL.納品日"
		
	end if
	'摘要CD/摘要名称/摘要文言
	xSql = xSql & " LEFT JOIN (SELECT H_発注F.部門CD,H_発注F.科目CD,H_発注F.企業食材CD,H_発注F.納品日,H_発注F.ID, "
	xSql = xSql & "                   H_発注F.摘要CD,M_摘要名称.摘要名称,H_発注F.摘要文言 "
	xSql = xSql & "            FROM H_発注F LEFT JOIN M_摘要名称 "
	xSql = xSql & "                         ON H_発注F.企業CD = M_摘要名称.企業CD "
	xSql = xSql & "                         AND H_発注F.仕入先CD = M_摘要名称.仕入先CD "
	xSql = xSql & "                         AND H_発注F.摘要CD = M_摘要名称.摘要CD "
	xSql = xSql & "			   WHERE H_発注F.企業CD = " & aglngKigyoCd 
	xSql = xSql & "			   AND H_発注F.店舗CD = " & aglngTenpoCd 
	xSql = xSql & "			   AND H_発注F.部門CD = " & aglngBumonCd 
	xSql = xSql & "			   AND H_発注F.発注締ﾌﾗｸﾞ = 0) AS WK_摘要" 
	xSql = xSql & "  ON WH_発注入力更新.部門CD = WK_摘要.部門CD"
	xSql = xSql & " AND WH_発注入力更新.食材CD = WK_摘要.企業食材CD"
	xSql = xSql & " AND WH_発注入力更新.納品日 = WK_摘要.納品日"
	xSql = xSql & " AND WH_発注入力更新.指定科目CD = WK_摘要.科目CD"
	'摘要区分
	xSql = xSql & " LEFT JOIN (SELECT 仕入先CD,摘要区分 FROM M_摘要管理 "
	xSql = xSql & "	  WHERE 企業CD = " & aglngKigyoCd & ") AS WK_摘要管理"	
	xSql = xSql & "  ON WH_発注入力更新.仕入先CD = WK_摘要管理.仕入先CD"
	xSql = xSql & " WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " AND WH_発注入力更新.ID = 'NON'"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afGetHachuData(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
		agintError = 99
		Exit Function
	End If
	
	'正常終了
	afGetHachuData = True
	
End Function

Function afGetHachuData_ZenBumon()
'************************************************************************
'*  関数名　　: afGetHachuData_ZenBumon() 
'*  機能概要　: 発注,実績データ取得(全部門入力用)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: afGetHachuData()を流用
'*  更新履歴　: Rev 11.10.7 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'************************************************************************
	Dim xSql			'SQL
	Dim xTemp			'Temp
	Dim xAryTemp()		'Temp
	Dim xAryYosokuZen()	'発注前日～ー７日(予算/予測)
	Dim xAryYosokuKon()	'発注日～＋６日(予算/予測)
	Dim xShienFlg		'発注支援数量(前週実績,自動発注)表示ﾌﾗｸﾞ
	Dim xKakeritu		'掛率


on error resume next

	afGetHachuData_ZenBumon = false
	
	if cstr(agstrZensyuRiyou)="1" or cstr(agintAutokbn)<>"0" then
	'発注支援表示判定(発注量部)
		xSql = " SELECT TOP 1 * FROM (SELECT * FROM WH_発注入力更新 "
		xSql = xSql & "			 WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "			   AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "            AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
		xSql = xSql & "	) AS WH_発注入力更新"
		xSql = xSql & " INNER JOIN (SELECT 部門CD,企業食材CD,納品日,ID,発注数量,発注金額,科目CD FROM H_発注F "
		xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
'		xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
		xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
		xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
		xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
		xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
		xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"

		select case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		case SQL_SUCCESS
			xShienFlg=false
			agstrTitleHyojiFlg=false
		case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			exit function
		case else
			agstrTitleHyojiFlg=true
			xShienFlg=true
		end select
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	if cstr(agstrZensyuRiyou)="1" then	'前週実績表示有り
	'掛率取得(伸率を前週実績に掛ける)
		xKakeritu = 1	'初期化
		select case cstr(agintAutokbn)	'自動発注区分
		case "1"
		'予測タイプ
			xSql = "SELECT COUNT(予測売上額),SUM(予測売上額) "
			xSql = xSql & "FROM H_日別売上予測F "
			xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
			xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
			xSql = xSql & "AND 対象日 >= '" & Format(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "AND 対象日 <= '" & Format(Dateadd("d",-1,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "GROUP BY 企業CD,店舗CD"
			select case cfMkArraySearchData(xSql,xTemp,xAryYosokuZen,false)
			case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				if cstr(xAryYosokuZen(0,0))="7" then	'予測が７日分ある場合
					xSql = "SELECT COUNT(予測売上額),SUM(予測売上額) "
					xSql = xSql & "FROM H_日別売上予測F "
					xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
					xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
					xSql = xSql & "AND 対象日 >= '" & agstrHacchuDay & "' "
					xSql = xSql & "AND 対象日 <= '" & Format(Dateadd("d",6,agstrHacchuDay),"yyyy/mm/dd") & "' "
					xSql = xSql & "GROUP BY 企業CD,店舗CD"
					select case cfMkArraySearchData(xSql,xTemp,xAryYosokuKon,false)
					case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
						if cstr(xAryYosokuKon(0,0))="7" then	'予測が７日分ある場合
							if cstr(xAryYosokuKon(1,0))<>"0" then
								xKakeritu = ccur(xAryYosokuKon(1,0))/ccur(xAryYosokuZen(1,0))
							end if
						end if	
					case SQL_DATA_NONE
					case else
						'エラー
						Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
						agintError = 97
						exit function
					end select
				end if
			case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				exit function
			end select
		case "2"
		'予算タイプ
			xSql = "SELECT count(金額),sum(金額) "
			xSql = xSql & "FROM A_日別売上予算F "
			xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
			xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
			xSql = xSql & "AND 売上日 >= '" & Format(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "AND 売上日 <= '" & Format(Dateadd("d",-1,agstrHacchuDay),"yyyy/mm/dd")  & "' "
			xSql = xSql & "GROUP BY 企業CD,店舗CD"
			select case cfMkArraySearchData(xSql,xTemp,xAryYosokuZen,false)
			case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				if cstr(xAryYosokuZen(0,0))="7" then	'予測が７日分ある場合
					xSql = "SELECT count(金額),sum(金額) "
					xSql = xSql & "FROM A_日別売上予算F "
					xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " " 
					xSql = xSql & "AND 店舗CD = " & aglngTenpoCd & " " 
					xSql = xSql & "AND 売上日 >= '" & agstrHacchuDay & "' "
					xSql = xSql & "AND 売上日 <= '" & Format(Dateadd("d",6,agstrHacchuDay),"yyyy/mm/dd") & "' "
					xSql = xSql & "GROUP BY 企業CD,店舗CD"
					select case cfMkArraySearchData(xSql,xTemp,xAryYosokuKon,false)
					case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
						if cstr(xAryYosokuKon(0,0))="7" then	'予測が７日分ある場合
							if cstr(xAryYosokuZen(1,0))<>"0" then
								xKakeritu = ccur(xAryYosokuKon(1,0))/ccur(xAryYosokuZen(1,0))
							end if
						end if	
					case SQL_NG
						'エラー
						Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
						agintError = 97
						exit function
					end select
				end if
			case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				exit function
			end select
		end select
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = " UPDATE WH_発注入力更新 SET"
	xSql = xSql & " 発注済数量=ISNULL(WK_発注済量.発注数量,0)"

	if xShienFlg=true And (CStr(Request("hidZumiKensaku")) <> "2") then
	'支援有り
		if cstr(agstrZensyuRiyou)="1" then
			xSql = xSql & ",発注量=ROUND(ROUND(IsNull(WK_前週実績.前週実績,0)/入数+0.49,0)*" & xKakeritu & ",0)"
			xSql = xSql & ",金額=ROUND((ROUND(ROUND(IsNull(WK_前週実績.前週実績,0)/入数+0.49,0)*" & xKakeritu & ",0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
		elseif aglngKamokuCd="0" then
			xSql = xSql & ",発注量=ROUND(ROUND(IsNull(WK_自動発注.発注予定数,0)/入数+0.49,0),0)"
			xSql = xSql & ",金額=ROUND((ROUND(ROUND(IsNull(WK_自動発注.発注予定数,0)/入数+0.49,0),0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
		end if
	else
	'支援無しまたは更新済検索押下時
		xSql = xSql & ",発注量=IsNull(WK_発注量.発注数量,0)"
		xSql = xSql & ",金額=ROUND((IsNull(WK_発注量.発注数量,0)+IsNull(WK_発注済量.発注数量,0))*入数*単価+0.49,0)"
	end if
	xSql = xSql & ",前回実績=WK_前回発注量.前回発注数量"
	xSql = xSql & ",前回発注日=WK_前回発注量.前回発注日"
'	if cstr(agintJissekiFlg)="1" then
	'前週実績表示有
		xSql = xSql & ",前週実績=IsNull(ROUND(WK_前週実績.前週実績/入数+0.49,0),NULL)"
'	end if
	if Request("hidMenuHyoji")="1" then
	'ﾒﾆｭｰ分表示有
		xSql = xSql & ",ﾒﾆｭｰ分=WK_ﾒﾆｭｰ予測.ﾒﾆｭｰ食材数量"
	end if
	if cstr(agintAutokbn)<>"0" then
	'自動発注
		xSql = xSql & ",自動計算区分=convert(varchar,convert(numeric,WK_自動発注.発注予定数))"
		xSql = xSql & ",在庫数=convert(varchar,convert(numeric,WK_自動発注.予測在庫数))"
		xSql = xSql & ",反映期限=WK_自動発注.反映期限日"
		xSql = xSql & ",発注方法=convert(varchar,WK_自動食材.自動計算区分) + convert(varchar,WK_自動食材.発注方法)"
		xSql = xSql & ",発注点=convert(varchar,convert(numeric,WK_自動食材.発注点))"
		xSql = xSql & ",適正在庫=convert(varchar,convert(numeric,WK_自動食材.適正在庫数))"
		xSql = xSql & ",安全在庫=convert(varchar,convert(numeric,WK_自動食材.安全在庫数))"
		xSql = xSql & ",定量数=convert(varchar,convert(numeric,WK_自動食材.定量数))"
	end if
	xSql = xSql & ",ID=IsNull(CONVERT(VARCHAR,WK_発注量.ID),'NEW')"
	xSql = xSql & ",摘要区分=IsNull(WK_摘要管理.摘要区分,0)"
	xSql = xSql & ",摘要CD=IsNull(WK_摘要.摘要CD,0)"
	xSql = xSql & ",摘要名称=IsNull(WK_摘要.摘要名称,'')"
	xSql = xSql & ",摘要文言=IsNull(WK_摘要.摘要文言,'')"
	xSql = xSql & " FROM WH_発注入力更新 "
	'発注量(入力済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
'	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"
	'発注済量(締済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,SUM(発注数量) AS 発注数量 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
'	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & " GROUP BY 部門CD,科目CD,企業食材CD,納品日) AS WK_発注済量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注済量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注済量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注済量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注済量.科目CD"
	'前回実績
	xSql = xSql & " LEFT JOIN " 
	xSql = xSql & "	(SELECT 発注日 AS 前回発注日,SUM(発注数量) AS 前回発注数量,WK_最終発注量.企業食材CD,部門CD,科目CD"
	xSql = xSql & "	FROM (SELECT * FROM H_発注F"
	xSql = xSql & "		  WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "		    AND 店舗CD = " & aglngTenpoCd
'	xSql = xSql & "	        AND 部門CD = " & aglngBumonCd
	xSql = xSql & "	        AND H_発注F.発注締ﾌﾗｸﾞ = 1) AS WK_最終発注量"
	xSql = xSql & "	INNER JOIN "
	xSql = xSql & "	(SELECT 企業食材CD,MAX(発注日) AS 前回日 "
	xSql = xSql & "	 FROM H_発注F "
	xSql = xSql & "	 WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "	   AND 店舗CD = " & aglngTenpoCd
'	xSql = xSql & "	   AND 部門CD = " & aglngBumonCd
	xSql = xSql & "	   AND H_発注F.発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & "	 GROUP BY 企業食材CD) AS WK_最終発注日 ON"
	xSql = xSql & "	WK_最終発注量.企業食材CD = WK_最終発注日.企業食材CD AND WK_最終発注量.発注日 = WK_最終発注日.前回日 " 
	xSql = xSql & "	GROUP BY 部門CD,WK_最終発注量.企業食材CD,発注日,科目CD) AS WK_前回発注量 "
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_前回発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_前回発注量.科目CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_前回発注量.企業食材CD"

	'if cstr(agintJissekiFlg)="1" then
	'前週実績表示有
		xSql = xSql & " LEFT JOIN (SELECT 部門CD,企業食材CD,仕入日,SUM(case when 伝票区分=1 then -仕入数量 else 仕入数量 end) AS 前週実績,科目CD FROM "
		xSql = xSql & "		 (SELECT * FROM S_仕入伝票HF "
		xSql = xSql & "		  WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		    AND 店舗CD = " & aglngTenpoCd 
'		xSql = xSql & "		    AND 部門CD = " & aglngBumonCd 
		xSql = xSql & "		    AND 伝票区分 <> 2 " 
		xSql = xSql & "		    AND 仕入日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "') AS 伝票HF"
		xSql = xSql & "		  LEFT JOIN S_仕入伝票MF ON 伝票HF.企業CD = S_仕入伝票MF.企業CD AND 伝票HF.企業伝票番号= S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "	     GROUP BY 部門CD,企業食材CD,仕入日,科目CD"
		xSql = xSql & "      UNION SELECT 部門CD,企業食材CD,振替日,数量,科目CD FROM "
		xSql = xSql & "           (SELECT 振替先部門CD 部門CD,企業食材CD,振替日,SUM(振替数量) 数量,科目CD FROM G_振替F"
		xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "              AND 振替先店舗CD = " & aglngTenpoCd 
'		xSql = xSql & "		         AND 振替先部門CD = " & aglngBumonCd 
		xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "            GROUP BY 振替先部門CD,企業食材CD,振替日,科目CD"
		xSql = xSql & "            UNION SELECT 振替元部門CD 部門CD,企業食材CD,振替日,-SUM(振替数量) 数量,科目CD FROM G_振替F"
		xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "              AND 振替元店舗CD = " & aglngTenpoCd 
'		xSql = xSql & "		         AND 振替元部門CD = " & aglngBumonCd 
		xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "            GROUP BY 振替元部門CD,企業食材CD,振替日,科目CD) WK_振替実績"
		xSql = xSql & "      ) AS WK_前週実績"
		xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_前週実績.部門CD"
		xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_前週実績.企業食材CD"
		xSql = xSql & "  AND CASE WHEN WH_発注入力更新.指定科目CD=0 THEN WH_発注入力更新.科目CD ELSE WH_発注入力更新.指定科目CD END = WK_前週実績.科目CD"
		xSql = xSql & "  AND WH_発注入力更新.納品日 = Replace(left(CONVERT(varchar,DATEADD(d,7,WK_前週実績.仕入日),120),10),'-','/')"
	'end if
	if Request("hidMenuHyoji")="1" then
	'ﾒﾆｭｰ分表示有
		xSql = xSql & " LEFT JOIN (SELECT 納品日,企業食材CD,訂正数量 AS ﾒﾆｭｰ食材数量,科目CD FROM H_ﾒﾆｭｰ予測訂正F "
		xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		         AND 店舗CD = " & aglngTenpoCd 
		xSql = xSql & "		         AND 納品日 >= '" & agstrHacchuDay & "') AS WK_ﾒﾆｭｰ予測"
		xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_ﾒﾆｭｰ予測.企業食材CD"
		xSql = xSql & "	AND WH_発注入力更新.納品日 = WK_ﾒﾆｭｰ予測.納品日"
		xSql = xSql & " AND WH_発注入力更新.指定科目CD = WK_ﾒﾆｭｰ予測.科目CD"
	end if
	if cstr(agintAutokbn)<>"0" then
	'自動発注
		xSql = xSql & " LEFT JOIN (SELECT 企業食材CD,自動計算区分,発注方法,発注点,適正在庫数,安全在庫数,定量数 FROM M_食材在庫情報 "
		xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		         AND 店舗CD = " & aglngTenpoCd & ") AS WK_自動食材"
		xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_自動食材.企業食材CD"
		xSql = xSql & " LEFT JOIN (SELECT 企業食材CD,納品日,発注予定数,[発注日・予測在庫数] AS 予測在庫数,反映期限日"
		xSql = xSql & "            FROM H_納品日別食材予定発注数F "
		xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "				 AND 店舗CD = " & aglngTenpoCd & " "
		xSql = xSql & "				 AND 納品日 >= '" & agstrHacchuDay & "') AS WK_自動発注"
		xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_自動発注.企業食材CD"
		xSql = xSql & "	AND WH_発注入力更新.納品日 = WK_自動発注.納品日"
	end if
	'摘要CD/摘要名称/摘要文言
	xSql = xSql & " LEFT JOIN (SELECT H_発注F.部門CD,H_発注F.科目CD,H_発注F.企業食材CD,H_発注F.納品日,H_発注F.ID, "
	xSql = xSql & "                   H_発注F.摘要CD,M_摘要名称.摘要名称,H_発注F.摘要文言 "
	xSql = xSql & "            FROM H_発注F LEFT JOIN M_摘要名称 "
	xSql = xSql & "                         ON H_発注F.企業CD = M_摘要名称.企業CD "
	xSql = xSql & "                         AND H_発注F.仕入先CD = M_摘要名称.仕入先CD "
	xSql = xSql & "                         AND H_発注F.摘要CD = M_摘要名称.摘要CD "
	xSql = xSql & "			   WHERE H_発注F.企業CD = " & aglngKigyoCd 
	xSql = xSql & "			   AND H_発注F.店舗CD = " & aglngTenpoCd 
'	xSql = xSql & "			   AND H_発注F.部門CD = " & aglngBumonCd 
	xSql = xSql & "			   AND H_発注F.発注締ﾌﾗｸﾞ = 0) AS WK_摘要" 
	xSql = xSql & "  ON WH_発注入力更新.部門CD = WK_摘要.部門CD"
	xSql = xSql & " AND WH_発注入力更新.食材CD = WK_摘要.企業食材CD"
	xSql = xSql & " AND WH_発注入力更新.納品日 = WK_摘要.納品日"
	xSql = xSql & " AND WH_発注入力更新.指定科目CD = WK_摘要.科目CD"
	'摘要区分
	xSql = xSql & " LEFT JOIN (SELECT 仕入先CD,摘要区分 FROM M_摘要管理 "
	xSql = xSql & "	  WHERE 企業CD = " & aglngKigyoCd & ") AS WK_摘要管理"	
	xSql = xSql & "  ON WH_発注入力更新.仕入先CD = WK_摘要管理.仕入先CD"
	xSql = xSql & " WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " AND WH_発注入力更新.ID = 'NON'"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afGetHachuData_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
		agintError = 99
		Exit Function
	End If
	
	'正常終了
	afGetHachuData_ZenBumon = True
	
End Function

Function afGetDataTbl()
'************************************************************************
'*  関数名      : function afGetDataTbl() 
'*  機能概要    : ワークテーブルから表示データ取得
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2003/12/12 Ver 001 版数を001とする  by 山村
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xAryTemp()
	
On Error Resume Next
	
	afGetDataTbl = False
	
	Erase agstrHyojiTbl			'表示配列クリア
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT WK_食材.食材名"
	xSql = xSql & "     , WK_食材.規格"
	xSql = xSql & "     , WK_食材.入数"
	xSql = xSql & "     , WK_食材.発注済数量"
	xSql = xSql & "     , WK_食材.発注量"
	xSql = xSql & "     , WK_食材.発注単位"
	xSql = xSql & "     , WK_食材.納品日"
	xSql = xSql & "     , WK_食材.単価"
	xSql = xSql & "     , WK_食材.金額"
	xSql = xSql & "     , WK_食材.前週実績"
	xSql = xSql & "     , WK_食材.前回発注日"
	xSql = xSql & "     , WK_食材.前回実績"
	xSql = xSql & "     , WK_食材.ﾒﾆｭｰ分"
	xSql = xSql & "     , WK_食材.調理単位"
	xSql = xSql & "     , WK_食材.仕入先名"
	xSql = xSql & "     , WK_食材.大分類名"
	xSql = xSql & "     , WK_食材.食材CD"
	xSql = xSql & "     , WK_食材.自動計算区分"
	xSql = xSql & "     , WK_食材.在庫数"
	xSql = xSql & "     , WK_食材.反映期限"
	xSql = xSql & "     , WK_食材.発注方法"
	xSql = xSql & "     , WK_食材.発注点"
	xSql = xSql & "     , WK_食材.適正在庫"
	xSql = xSql & "     , WK_食材.安全在庫"
	xSql = xSql & "     , WK_食材.自動入力"
	xSql = xSql & "     , WK_食材.定量数"
	xSql = xSql & "     , CASE WHEN WK_食材.摘要CD <> 0"
	xSql = xSql & "            THEN '有'"
	xSql = xSql & "            ELSE CASE WHEN WK_食材.摘要文言 <> '' THEN '有' ELSE '' END"
	xSql = xSql & "        END AS 摘要 "
	xSql = xSql & "     , WK_食材.摘要区分 "
'↓ FROM ↓
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM WH_発注入力更新"
	xSql = xSql & "         WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & "           AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "           AND 部門CD = " & aglngBumonCd
	xSql = xSql & "           AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
	If aglngDaibunruiCd <> "0" Then
		xSql = xSql & "           AND 大分類CD = " & aglngDaibunruiCd & " "
	End If
	If (Not IsNull(agstrSyokuzaiName)) And agstrSyokuzaiName <> "" Then
		xSql = xSql & "           AND (食材名 like '%" & Trim(agstrSyokuzaiName) & "%' OR 食材ｶﾅ名 like '%" & Trim(agstrSyokuzaiKana) & "%') "
	End If
	If cstr(agstrHaisoKbn) = "0" Then 
		'条件が仕入先CD
		If agstrShiireCd <> "0" Then
			xSql = xSql & "           AND 仕入先CD = " & agstrShiireCd & " "
			xSql = xSql & "           AND 配送部門CD = 0 "
		End If
	Else
		'条件が配送部門CD
		xSql = xSql & "           AND 配送部門CD = " & agstrShiireCd & " "
	End If
	Select Case CStr(Request("hidZumiKensaku"))
		Case "1"		' 発注済検索押下時
			xSql = xSql & "           AND (発注済数量 <> 0 OR 発注量 <> 0) "
		Case "2"		' 更新済検索押下時
			xSql = xSql & "           AND 発注量 <> 0 "
		Case Else
	End Select
	xSql = xSql & "       ) AS WK_食材"
	If agstrHBunruiCd <> "0" Then
		'発注分類CDが検索条件に存在する時
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "             , 優先順位"
		If left(agstrHBunruiCd,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "         WHERE M_店舗.企業CD = " & aglngKigyoCd 
			xSql = xSql & "           AND M_店舗.店舗CD = " & aglngTenpoCd
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(agstrHBunruiCd,len(agstrHBunruiCd)-1)
		Else
			'発注分類CDが検索条件
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
			xSql = xSql & "           AND 発注分類CD = " & agstrHBunruiCd
		End If
		xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "    ON WK_食材.食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	End If
'↓ ORDER BY ↓
	xSql = xSql & " ORDER BY"
	If CInt(agDispPhase) = G_CON_PHASE_SHIIRE Then
		xSql = xSql & "       WK_食材.納品日"
		If agstrHBunruiCd <> "0" Then
			xSql = xSql & "     , WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		End If
		xSql = xSql & "     , WK_食材.大分類CD"
	Else
		If agstrHBunruiCd <> "0" Then
			xSql = xSql & "       WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
			xSql = xSql & "     , WK_食材.大分類CD"
		Else
			xSql = xSql & "       WK_食材.大分類CD"
		End If
	End If
	xSql = xSql & "     , WK_食材.中分類CD"
	xSql = xSql & "     , WK_食材.食材CD"
		
	'SQL実行
	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"), agintHyojiKensu, aglngRecNum, aglngRecCnt, agstrHyojiTbl, False)
	'操作ログ出力(検索終了時)
    If Request("hidPhase") <> "2" Then
		'ページ移動時は出力対象外
		Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If
	Select Case agstrHyojiResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			afGetDataTbl = true
			agintError = 99
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDataTbl(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
	If (agstrTitleHyojiFlg<>False And CStr(agintAutokbn)<>"0") Or (agstrTitleHyojiFlg<>False And CStr(agstrZensyuRiyou)="1") Then
		'発注支援表示判定(発注量部)
		xSql = ""
		xSql = xSql & "SELECT TOP 1 *"
		xSql = xSql & "  FROM (SELECT *"
		xSql = xSql & "          FROM WH_発注入力更新 "
		xSql = xSql & "         WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "           AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "           AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
		xSql = xSql & "       ) AS WH_発注入力更新"
		If CStr(agstrZensyuRiyou) = "1" Then
			'前週実績表示有
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT 部門CD"
			xSql = xSql & "             , 企業食材CD"
			xSql = xSql & "             , 仕入日"
			xSql = xSql & "             , SUM(仕入数量) AS 前週実績"
			xSql = xSql & "             , 科目CD"
			xSql = xSql & "          FROM (SELECT *"
			xSql = xSql & "                  FROM S_仕入伝票HF"
			xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "                   AND 店舗CD = " & aglngTenpoCd 
			xSql = xSql & "                   AND 部門CD = " & aglngBumonCd 
			xSql = xSql & "                   AND 仕入日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
			xSql = xSql & "               ) AS 伝票HF"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               S_仕入伝票MF"
			xSql = xSql & "            ON 伝票HF.企業CD = S_仕入伝票MF.企業CD"
			xSql = xSql & "           AND 伝票HF.企業伝票番号= S_仕入伝票MF.企業伝票番号"
			xSql = xSql & "	        GROUP BY"
			xSql = xSql & "               部門CD, 企業食材CD, 仕入日, 科目CD"
			xSql = xSql & "         UNION "
			xSql = xSql & "        SELECT 部門CD,企業食材CD,振替日,数量,科目CD"
			xSql = xSql & "          FROM (SELECT 振替先部門CD 部門CD, 企業食材CD, 振替日, SUM(振替数量) 数量, 科目CD"
			xSql = xSql & "                  FROM G_振替F"
			xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "                   AND 振替先店舗CD = " & aglngTenpoCd 
			xSql = xSql & "                   AND 振替先部門CD = " & aglngBumonCd 
			xSql = xSql & "                   AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
			xSql = xSql & "                 GROUP BY"
			xSql = xSql & "                       振替先部門CD, 企業食材CD, 振替日, 科目CD"
			xSql = xSql & "                 UNION "
			xSql = xSql & "                SELECT 振替元部門CD 部門CD, 企業食材CD, 振替日, -SUM(振替数量) 数量, 科目CD"
			xSql = xSql & "                  FROM G_振替F"
			xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "                   AND 振替元店舗CD = " & aglngTenpoCd 
			xSql = xSql & "                   AND 振替元部門CD = " & aglngBumonCd 
			xSql = xSql & "                   AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
			xSql = xSql & "                 GROUP BY"
			xSql = xSql & "                       振替元部門CD,企業食材CD,振替日,科目CD"
			xSql = xSql & "               ) WK_振替実績"
			xSql = xSql & "       ) WK_前週実績"
			xSql = xSql & "    ON WH_発注入力更新.部門CD = WK_前週実績.部門CD"
			xSql = xSql & "   AND WH_発注入力更新.食材CD = WK_前週実績.企業食材CD"
			xSql = xSql & "   AND WH_発注入力更新.納品日 = DATEADD(d,7,WK_前週実績.仕入日)"
			xSql = xSql & "   AND CASE WHEN WH_発注入力更新.指定科目CD=0 THEN WH_発注入力更新.科目CD ELSE WH_発注入力更新.指定科目CD END = WK_前週実績.科目CD"
		Else
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT 企業食材CD"
			xSql = xSql & "             , 納品日"
			xSql = xSql & "             , 発注予定数"
			xSql = xSql & "             , [発注日・予測在庫数] AS 予測在庫数"
			xSql = xSql & "             , 反映期限日"
			xSql = xSql & "          FROM H_納品日別食材予定発注数F "
			xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
			xSql = xSql & "           AND 納品日 >= '" & agstrHacchuDay & "'"
			xSql = xSql & "       ) AS WK_自動発注"
			xSql = xSql & "    ON WH_発注入力更新.食材CD = WK_自動発注.企業食材CD"
			xSql = xSql & "   AND WH_発注入力更新.納品日 = WK_自動発注.納品日"
		End If
				
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
			Case SQL_SUCCESS
				agstrTitleHyojiFlg = True
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetDataTbl(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				Exit Function
			Case else
				agstrTitleHyojiFlg = False
		End Select
	End If
    
	'正常終了
	afGetDataTbl = True

End Function

Function afGetDataTbl_ZenBumon()
'************************************************************************
'*  関数名      : function afGetDataTbl_ZenBumon() 
'*  機能概要    : ワークテーブルから表示データ取得(全部門入力用)
'*  戻り値      : True:成功、False:失敗
'*  備考        : afGetDataTbl()を流用
'*  更新履歴    : Rev 11.10.6 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
	Dim xSql
	Dim xSql_From
	Dim xTemp
	Dim xAryTemp()

On Error Resume Next

	afGetDataTbl_ZenBumon = False
	
	Erase agstrHyojiTbl			'表示配列クリア
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT WK_食材.食材名"
	xSql = xSql & "     , WK_食材.規格"
	xSql = xSql & "     , WK_食材.入数"
	xSql = xSql & "     , SUM(WK_食材.発注済数量) 発注済数量"
	xSql = xSql & "     , '' 発注量"
	xSql = xSql & "     , WK_食材.発注単位"
	xSql = xSql & "     , WK_食材.納品日"
	xSql = xSql & "     , WK_食材.単価"
	xSql = xSql & "     , SUM(WK_食材.金額) 金額"
	xSql = xSql & "     , SUM(WK_食材.前週実績) 前週実績"
	xSql = xSql & "     , MAX(WK_食材.前回発注日) 前回発注日"
	xSql = xSql & "     , SUM(WK_食材.前回実績) 前回実績"
	xSql = xSql & "     , WK_食材.ﾒﾆｭｰ分"
	xSql = xSql & "     , WK_食材.調理単位"
	xSql = xSql & "     , WK_食材.仕入先名"
	xSql = xSql & "     , WK_食材.大分類名"
	xSql = xSql & "     , WK_食材.食材CD"
	xSql = xSql & "     , WK_食材.自動計算区分"
	xSql = xSql & "     , WK_食材.在庫数"
	xSql = xSql & "     , WK_食材.反映期限"
	xSql = xSql & "     , WK_食材.発注方法"
	xSql = xSql & "     , WK_食材.発注点"
	xSql = xSql & "     , WK_食材.適正在庫"
	xSql = xSql & "     , WK_食材.安全在庫"
	xSql = xSql & "     , WK_食材.自動入力"
	xSql = xSql & "     , WK_食材.定量数"
	xSql = xSql & "     , MAX(CASE WHEN WK_食材.摘要CD <> 0 "
	xSql = xSql & "                THEN '有' "
	xSql = xSql & "                ELSE (CASE WHEN WK_食材.摘要文言 <> '' THEN '有' ELSE '' END) "
	xSql = xSql & "            END ) AS 摘要"
	xSql = xSql & "     , WK_食材.摘要区分"	
'↓ FROM ↓
	xSql_From = ""
	xSql_From = xSql_From & "  FROM (SELECT *"
	xSql_From = xSql_From & "          FROM WH_発注入力更新"
	xSql_From = xSql_From & "         WHERE SESSIONID = '" & agstrWkID & "'"
	xSql_From = xSql_From & "           AND 作成日時 = '" & agstrWkTime & "'"
	xSql_From = xSql_From & "           AND 部門CD <> 0 "
	xSql_From = xSql_From & "           AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
	If aglngDaibunruiCd <> "0" Then
		xSql_From = xSql_From & "           AND 大分類CD = " & aglngDaibunruiCd & " "
	End If
	If (Not IsNull(agstrSyokuzaiName)) And agstrSyokuzaiName <> "" Then
		xSql_From = xSql_From & "           AND (食材名 like '%" & Trim(agstrSyokuzaiName) & "%' OR 食材ｶﾅ名 like '%" & Trim(agstrSyokuzaiKana) & "%') "
	End If
	If CStr(agstrHaisoKbn) = "0" Then 
		'条件が仕入先CD
		If agstrShiireCd <> "0" Then
			xSql_From = xSql_From & "           AND 仕入先CD = " & agstrShiireCd & " "
			xSql_From = xSql_From & "           AND 配送部門CD = 0 "
		End If
	Else
		'条件が配送部門CD
		xSql_From = xSql_From & "           AND 配送部門CD = " & agstrShiireCd & " "
	End If
	Select Case CStr(Request("hidZumiKensaku"))
		Case "1"		' 発注済検索押下時
			xSql_From = xSql_From & "           AND (発注済数量 <> 0 OR 発注量 <> 0) "
		Case "2"		' 更新済検索押下時
			xSql_From = xSql_From & "           AND 発注量 <> 0 "
		Case Else
	End Select
	xSql_From = xSql_From & "       ) AS WK_食材"
	If agstrHBunruiCd <> "0" then
		xSql_From = xSql_From & " INNER JOIN"
		xSql_From = xSql_From & "       (SELECT 食材CD"
		xSql_From = xSql_From & "             , 優先順位"
		'発注分類CDが検索条件に存在する時
		If Left(agstrHBunruiCd,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql_From = xSql_From & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql_From = xSql_From & "         INNER JOIN"
			xSql_From = xSql_From & "               M_店舗"
			xSql_From = xSql_From & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql_From = xSql_From & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql_From = xSql_From & "         WHERE M_店舗.企業CD = " & aglngKigyoCd 
			xSql_From = xSql_From & "           AND M_店舗.店舗CD = " & aglngTenpoCd & " "
			xSql_From = xSql_From & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(agstrHBunruiCd, Len(agstrHBunruiCd)-1)
		Else
			'発注分類CDが検索条件
			xSql_From = xSql_From & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql_From = xSql_From & "         WHERE 企業CD = " & aglngKigyoCd & " "
			xSql_From = xSql_From & "           AND 店舗CD = " & aglngTenpoCd & " "
			xSql_From = xSql_From & "           AND 発注分類CD = " & agstrHBunruiCd
		End If
		xSql_From = xSql_From & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql_From = xSql_From & "    ON WK_食材.食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	End If
	xSql = xSql & xSql_From
'↓ GROUP BY ↓
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_食材.食材名"
	xSql = xSql & "     , WK_食材.規格"
	xSql = xSql & "     , WK_食材.入数"
	xSql = xSql & "     , WK_食材.発注単位"
	xSql = xSql & "     , WK_食材.納品日"
	xSql = xSql & "     , WK_食材.単価"
	xSql = xSql & "     , WK_食材.ﾒﾆｭｰ分"
	xSql = xSql & "     , WK_食材.調理単位"
	xSql = xSql & "     , WK_食材.仕入先名"
	xSql = xSql & "     , WK_食材.大分類名"
	xSql = xSql & "     , WK_食材.食材CD"
	xSql = xSql & "     , WK_食材.自動計算区分"
	xSql = xSql & "     , WK_食材.在庫数"
	xSql = xSql & "     , WK_食材.反映期限"
	xSql = xSql & "     , WK_食材.発注方法"
	xSql = xSql & "     , WK_食材.発注点"
	xSql = xSql & "     , WK_食材.適正在庫"
	xSql = xSql & "     , WK_食材.安全在庫"
	xSql = xSql & "     , WK_食材.自動入力"
	xSql = xSql & "     , WK_食材.定量数"
	xSql = xSql & "     , WK_食材.摘要区分"
	xSql = xSql & "     , WK_食材.大分類CD"
	xSql = xSql & "     , WK_食材.中分類CD"
	If agstrHBunruiCd <> "0" Then
		xSql = xSql & "     , WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	End If
'↓ ORDER BY ↓
	xSql = xSql & " ORDER BY"
	If CInt(agDispPhase) = G_CON_PHASE_SHIIRE Then
		xSql = xSql & "       WK_食材.納品日"
		If agstrHBunruiCd <> "0" Then
			xSql = xSql & "     , WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		End If
		xSql = xSql & "     , WK_食材.大分類CD"
	Else
		If agstrHBunruiCd <> "0" Then
			xSql = xSql & "       WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
			xSql = xSql & "     , WK_食材.大分類CD"
		Else
			xSql = xSql & "       WK_食材.大分類CD"
		End If
	End If
	xSql = xSql & "     , WK_食材.中分類CD"
	xSql = xSql & "     , WK_食材.食材CD"
	'SQL実行
	agstrHyojiResult = cfMkSearchTbl(xSql, Request("hidPageHoukou"), agintHyojiKensu, aglngRecNum, aglngRecCnt, agstrHyojiTbl, False)
	'操作ログ出力(検索終了時)
	If Request("hidPhase") <> "2" Then
		'ページ移動時は出力対象外
		Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If
	Select Case agstrHyojiResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			afGetDataTbl_ZenBumon = True
			agintError = 99
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDataTbl_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			Exit Function
	End Select
	
	
	'■■■■■■■■■■■■■■■■■■■■■■
	'■全部門発注量取得
	'■■■■■■■■■■■■■■■■■■■■■■
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT WK_食材.部門CD"
	xSql = xSql & "     , WK_食材.食材CD"
	xSql = xSql & "     , WK_食材.発注量"
	xSql = xSql & "     , WK_食材.発注済数量"
	xSql = xSql & xSql_From
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, agstrZenBumonTbl, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			afGetDataTbl_ZenBumon = True
			agintError = 99
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDataTbl_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
	if (agstrTitleHyojiFlg<>false and cstr(agintAutokbn)<>"0") or (agstrTitleHyojiFlg<>false and cstr(agstrZensyuRiyou)="1") then
		'発注支援表示判定(発注量部)
		xSql = " SELECT TOP 1 * FROM (SELECT * FROM WH_発注入力更新 "
		xSql = xSql & "			 WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "			   AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "            AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
		xSql = xSql & "			) AS WH_発注入力更新"
		if cstr(agstrZensyuRiyou)="1" then
			'前週実績表示有
			xSql = xSql & " INNER JOIN (SELECT 部門CD,企業食材CD,仕入日,SUM(仕入数量) AS 前週実績,科目CD FROM "
			xSql = xSql & "		 (SELECT * FROM S_仕入伝票HF "
			xSql = xSql & "		  WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "		    AND 店舗CD = " & aglngTenpoCd 
			xSql = xSql & "		    AND 部門CD = " & aglngBumonCd 
			xSql = xSql & "		    AND 仕入日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "') AS 伝票HF"
			xSql = xSql & "		  LEFT JOIN S_仕入伝票MF ON 伝票HF.企業CD = S_仕入伝票MF.企業CD AND 伝票HF.企業伝票番号= S_仕入伝票MF.企業伝票番号"
			xSql = xSql & "	     GROUP BY 部門CD,企業食材CD,仕入日,科目CD "
			xSql = xSql & "      UNION SELECT 部門CD,企業食材CD,振替日,数量,科目CD FROM "
			xSql = xSql & "           (SELECT 振替先部門CD 部門CD,企業食材CD,振替日,SUM(振替数量) 数量,科目CD FROM G_振替F"
			xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "              AND 振替先店舗CD = " & aglngTenpoCd 
			xSql = xSql & "		         AND 振替先部門CD = " & aglngBumonCd 
			xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
			xSql = xSql & "            GROUP BY 振替先部門CD,企業食材CD,振替日,科目CD"
			xSql = xSql & "            UNION SELECT 振替元部門CD 部門CD,企業食材CD,振替日,-SUM(振替数量) 数量,科目CD FROM G_振替F"
			xSql = xSql & "            WHERE 企業CD = " & aglngKigyoCd 
			xSql = xSql & "              AND 振替元店舗CD = " & aglngTenpoCd 
			xSql = xSql & "		         AND 振替元部門CD = " & aglngBumonCd 
			xSql = xSql & "		         AND 振替日 >= '" & FORMAT(DateAdd("d",-7,agstrHacchuDay),"yyyy/mm/dd") & "'"
			xSql = xSql & "            GROUP BY 振替元部門CD,企業食材CD,振替日,科目CD) WK_振替実績 ) WK_前週実績"
			xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_前週実績.部門CD"
			xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_前週実績.企業食材CD"
			xSql = xSql & "  AND WH_発注入力更新.納品日 = DATEADD(d,7,WK_前週実績.仕入日)"
			xSql = xSql & "  AND CASE WHEN WH_発注入力更新.指定科目CD=0 THEN WH_発注入力更新.科目CD ELSE WH_発注入力更新.指定科目CD END = WK_前週実績.科目CD"
		else
			xSql = xSql & " INNER JOIN (SELECT 企業食材CD,納品日,発注予定数,[発注日・予測在庫数] AS 予測在庫数,反映期限日"
			xSql = xSql & "            FROM H_納品日別食材予定発注数F "
			xSql = xSql & "			   WHERE 企業CD = " & aglngKigyoCd & " "
			xSql = xSql & "				 AND 店舗CD = " & aglngTenpoCd & " "
			xSql = xSql & "				 AND 納品日 >= '" & agstrHacchuDay & "') AS WK_自動発注"
			xSql = xSql & "	 ON WH_発注入力更新.食材CD = WK_自動発注.企業食材CD"
			xSql = xSql & "	AND WH_発注入力更新.納品日 = WK_自動発注.納品日"
		end if
		'SQL実行
		select case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
			case SQL_SUCCESS
				agstrTitleHyojiFlg=true
			case SQL_NG
				Call csOutputLogTxt(err.number, "afGetDataTbl_ZenBumon(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				agintError = 97
				exit function
			case else
				agstrTitleHyojiFlg=false
		end select
		
	end if
	
	'正常終了
	afGetDataTbl_ZenBumon = True

End Function

'************************************************************************
'*  関数名　　: afGetBumon
'*  機能概要　: 部門を取得
'*  引数　　　: rArrBumon
'*  戻り値	  : True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'************************************************************************
Function afGetBumon(ByRef rArrBumon)
	Dim xSql
	Dim xCount
	Dim xResult
	
	afGetBumon = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     B.部門CD"
	xSql = xSql & "     , B.部門名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_部門 B "
	xSql = xSql & " WHERE"
	xSql = xSql & "     B.企業CD = " & Session("wk_ComCD")
	xSql = xSql & "     AND B.店舗CD = " & Request("hidTenpoCd")
	xSql = xSql & "     AND B.終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"

	'SQL実行
	xResult = cfMkArraySearchData(xSql, xCount, rArrBumon, False)
	Select Case xResult
		Case SQL_DATA_NONE
			'有効な部門が無い場合、発注条件設定画面へ遷移
%>
			<script type="text/javascript">
				top.location.href = "../ghf010/default.asp";
			</script>
<%
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(html.asp):" & err.Description & "【SQL】" & xStr, "Error",SESSION("PROCID"))
			asHTMLError_PC(99)
			Exit Function
		Case SQL_SUCCESS
			If 10 < xCount Then
				'有効な部門が11以上の場合、発注条件設定画面へ遷移
%>
				<script type="text/javascript">
					top.location.href = "../ghf010/default.asp?pPop=2";
				</script>
<%
				Exit Function
			End If
	End Select

	afGetBumon = True
End Function

Function afIsZenBumon()
'************************************************************************
'*  関数名		: afIsZenBumon() 
'*  機能概要	: 全部門入力か判断
'*  引数		: なし
'*  戻り値		: True 全部門, False 全部門でない
'*  備考		:
'*  更新履歴	: Rev 11.10.6 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'************************************************************************

	'(引継ぎ)部門CD=0で(引継ぎ)部門別入力区分=1の場合、全部門入力
	If Request("hidBumonCd") = "0" And Request("hidBumonInputKbn") = "1" Then
		afIsZenBumon = True
	Else
		afIsZenBumon = False
	End If
	
End Function
%>

<%
Function afGetTanaoroshi_Common(xKigyoCode, xTenpoCode, xBumonCode)
'************************************************************************
'*  関数名		: Function afGetTanaoroshi_Common() 
'*  版数		: 001
'*  機能概要	: 棚卸日取得を取得
'*  引数		: xKigyoCode : 企業コード
'*				: xTenpoCode : 店舗コード
'*				: xBumonCode : 部門コード
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xSql
	
	afGetTanaoroshi_Common = False
	
	xSql = ""
	xSql = xSql & " SELECT MAX(年月日) AS 最終棚卸日 "
	xSql = xSql & " FROM G_棚卸F "
	xSql = xSql & "	WHERE 企業CD = " & xKigyoCode & " "
	xSql = xSql & "	AND 店舗CD = " & xTenpoCode & " "
	xSql = xSql & "	AND 部門CD = " & xBumonCode & " "
	xSql = xSql & "	AND (年月日 = '" & agstrHacchuDay & "'"
	xSql = xSql & "	    OR 年月日 = '" & DateAdd("d",-1,agstrHacchuDay) & "')"
	'SQL実行
	Select Case cfGetSearchData(xSql, agstrTanaoroshiDay, False)
		Case SQL_DATA_NONE
			agstrTanaoroshiDay = ""
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTanaoroshi_Common(meisaicommon.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
			agintError = 97
			Exit Function
	End Select
		
	'正常終了
	afGetTanaoroshi_Common = True
	
End Function
%>
