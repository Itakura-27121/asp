<!-- list.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業態マスタの検索結果領域を作成する
'*  備考　　　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
'検索画面用変数
Dim agstrTblData()		'検索結果データ
Dim agstrTblData_k()	'検索結果データ(企業基本設定用)
Dim aglngRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrResultFlg      '検索結果フラグ
Dim aglngCnt			'カウンタ
Dim aglngCnt_k			'カウンタ(企業基本設定用)

' ---- 検索条件 ----
Dim agintHyoujiKensu	'表示件数
Dim agintConfigDisp		'表示内容
Dim agintTenpoCodeF		'店舗CDF
Dim agintTenpoCodeT		'店舗CDT
Dim agintTenpoCodeType	'店舗CDタイプ
Dim agstrTenpoName		'店舗名
Dim agintTenpoNameType	'店舗名タイプ
Dim agintConfigStatus	'閾値設定
Dim agintSortOrder		'表示順

Dim agintKensakuHoukou  '前へ or 次へ

Dim agintDataGet        '明細データが取得できたか否か

'検索画面用定数
Const INIT_DISP_CNT = 5     '初期表示件数
Const SEARCH_EXIST_DATA = 1 '基本設定="設定有"
Const SEARCH_NO_DATA = 2    '基本設定="未設定"
Const SEARCH_ALL = 3        '基本設定="全て"

	'結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'業態検索画面メイン処理呼び出し
	Call asSearchMain()
%>

<%
Sub asSearchMain()
'************************************************************************
'*  関数名　　: Sub asSearchMain() 
'*  版数　　　: 001
'*  機能概要　: 条件による業態の検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim xWhere_Shikiichi
Dim xWhere_Tenpo

Dim xTenpo_SubQuery

	'検索条件取得
	'初期値(画面の初期ロード時)
	agintHyoujiKensu = INIT_DISP_CNT
	agintKihonSettei = SEARCH_ALL
	agintKensakuHoukou = 0
	aglngRcdNum = 0
	
	Set objBASP = Server.CreateObject("BASP21")
	
	
	'表示対象件数
	agintHyoujiKensu = CInt(Trim(CStr(Request("DispMaxCnt"))))
	
	'表示内容(1:全て 2:業態のみ)
	agintConfigDisp = CInt(Trim(CStr(Request("ConfigDisp"))))

	'店舗CDF
	agintTenpoCodeF = Trim(CStr(Request("TenpoCodeF")))
	'店舗CDT
	agintTenpoCodeT = Trim(CStr(Request("TenpoCodeT")))
	
	'店舗CDタイプ(0:値指定 1:範囲指定)
	agintTenpoCodeType = CInt(Trim(CStr(Request("TenpoCodeType"))))
	
	'店舗名
	agstrTenpoName = objBASP.Base64(Trim(CStr(Request("TenpoName"))), 5)
	
	'店舗名タイプ(0:曖昧 1:完全一致 2:前方一致 3:後方一致)
	agintTenpoNameType = CInt(Trim(CStr(Request("TenpoNameType"))))

	'閾値設定(1:設定済 2:未設定 3:全て)
	agintConfigStatus = CInt(Trim(CStr(Request("ConfigStatus"))))

	'表示順(1:業態CD 2:店舗CD)
	agintSortOrder = CInt(Trim(CStr(Request("SortOrder"))))
	
	'検索方向
	agintKensakuHoukou = CInt(Trim(CStr(Request("Houkou"))))
	
	'レコード番号
	aglngRcdNum = CInt(Trim(CStr(Request("RcdNumber"))))
	
	
    '企業基本設定の有無をチェック
    xStr = "SELECT 総人件費率,PA人件費率,原価率 "
    xStr = xStr & " FROM M_FL管理閾値設定"
    xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD")
    xStr = xStr & " and   業態CD = 0 "
    xStr = xStr & " and   店舗CD = 0 "

    Select Case cfMkArraySearchData(xStr,aglngCnt_k,agstrTblData_k,True)
    case SQL_DATA_NONE
		redim agstrTblData_k(2,0)
    Case SQL_NG
        'エラー時の処理
        Call csOutputLogTxt(Err.Number, "asSearchMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Call asSearchErrorHTML(SQL_NG)
        Exit Sub
    End Select
    
    '月度開始日を取得
	xStartDay = afGetGetsudoStartDate(Session("wk_ComCD"))


	'---SQL共通化---
	'閾値設定条件
	'【xWhere_Shikiichi】
	Select Case agintConfigStatus
	Case SEARCH_EXIST_DATA
	'設定有
		xWhere_Shikiichi = " AND M_FL管理閾値設定.企業CD IS NOT NULL "
	Case SEARCH_NO_DATA
	'設定なし
		xWhere_Shikiichi = " AND M_FL管理閾値設定.企業CD IS NULL "
	end select
	
    '店舗CD条件(0:値指定 1:範囲指定)
    '【xWhere_Tenpo】
    If agintTenpoCodeType = 0 And agintTenpoCodeF <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND M_店舗.店舗CD = " & agintTenpoCodeF
    End If

    If agintTenpoCodeType = 1 And agintTenpoCodeF <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND M_店舗.店舗CD >= " & agintTenpoCodeF
    End If

    If agintTenpoCodeType = 1 And agintTenpoCodeT <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND M_店舗.店舗CD <= " & agintTenpoCodeT
    End If

    '店舗名称条件
    '【xWhere_Tenpo】
    If agintTenpoNameType = 0 And agstrTenpoName <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND 店舗名称 LIKE '%" & agstrTenpoName & "%'"
    End If
    If agintTenpoNameType = 1 And agstrTenpoName <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND 店舗名称 = '" & agstrTenpoName & "'"
    End If
    If agintTenpoNameType = 2 And agstrTenpoName <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND 店舗名称 LIKE '" & agstrTenpoName & "%'"
    End If
    If agintTenpoNameType = 3 And agstrTenpoName <> "" Then
        xWhere_Tenpo = xWhere_Tenpo & " AND 店舗名称 LIKE '%" & agstrTenpoName & "'"
    End If
	

	'店舗マスタのサブクエリ
	'【xTenpo_SubQuery】
	xTenpo_SubQuery = " FROM M_店舗 "

	'店舗絞込み用のｻﾌﾞｸｴﾘ
	xTenpo_SubQuery = xTenpo_SubQuery & " INNER JOIN ("
	xTenpo_SubQuery = xTenpo_SubQuery &   cfGetSelectedTenpoSubQuery(0, Trim(CStr(Session("wk_ComCD"))), Session("LogonID"), 0, xStartDay, Trim(CStr(Session("wk_ComCD"))), 0)
	xTenpo_SubQuery = xTenpo_SubQuery & " ) WK_選択店舗 "
	xTenpo_SubQuery = xTenpo_SubQuery & " ON  M_店舗.企業CD = WK_選択店舗.企業CD "
	xTenpo_SubQuery = xTenpo_SubQuery & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "


	if (agintConfigDisp = 2) then
	'表示内容：業態のみ
	
		'SQL文(業態のみ)
		xStr = "SELECT M_業態.業態CD,M_業態.業態名称, "
	    xStr = xStr & " 総人件費率,PA人件費率,原価率"
		xStr = xStr & " FROM M_業態"
		xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
		xStr = xStr & " ON  M_業態.企業CD = M_FL管理閾値設定.企業CD"
		xStr = xStr & " AND M_業態.業態CD = M_FL管理閾値設定.業態CD"
		xStr = xStr & " AND M_FL管理閾値設定.店舗CD = 0"
		xStr = xStr & " where M_業態.企業CD = " & Session("WK_ComCD")
		
		'閾値設定条件
		xStr = xStr & xWhere_Shikiichi
		
		xStr = xStr & " order by M_業態.業態CD"	
		
	else
	'表示内容：全て
		
		'店舗明細データ
		xStr = "SELECT M_店舗.業態CD,M_業態.業態名称,"
        xStr = xStr & " M_店舗.店舗CD,M_店舗.店舗名称,"
       xStr = xStr & " 総人件費率,PA人件費率,原価率"
		
		'M_店舗
		xStr = xStr & xTenpo_SubQuery

		'M_業態
		xStr = xStr & " LEFT JOIN M_業態"
		xStr = xStr & " ON  M_店舗.企業CD = M_業態.企業CD"
		xStr = xStr & " AND M_店舗.業態CD = M_業態.業態CD"
		
		'業態ごとのデータ		
		xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
		xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = M_FL管理閾値設定.店舗CD"
		xStr = xStr & " AND M_FL管理閾値設定.業態CD = 0"
		
		xStr = xStr & " where M_店舗.企業CD = " & Session("WK_ComCD") 

		'閾値設定条件
		xStr = xStr & xWhere_Shikiichi
		
		'店舗追加条件
		xStr = xStr & xWhere_Tenpo

		
 		'表示順(1:業態CD 2:店舗CD)
		If (agintSortOrder = 2) Then
		    xStr = xStr & " order by M_店舗.店舗CD"
		End If			
		
		
        '表示順
        if (agintSortOrder = 1) Then
        '1:業態順(業態CD順を選択した場合はUNION)
        
			'■UNION①
			'業態ごとのデータ
            xStr = xStr & " UNION "
            xStr = xStr & " SELECT M_業態.業態CD,M_業態.業態名称,0,null, "
            xStr = xStr & " 総人件費率,PA人件費率,原価率"

            'M_業態
            xStr = xStr & " From M_業態"
            
			'M_店舗
            xStr = xStr & " LEFT JOIN M_店舗"
            xStr = xStr & " ON  M_業態.企業CD = M_店舗.企業CD"
            xStr = xStr & " AND M_業態.業態CD = M_店舗.業態CD"
            xStr = xStr & " AND M_店舗.店舗区分 = 0 "

            'M_FL管理閾値設定
            xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
            xStr = xStr & " ON  M_業態.企業CD = M_FL管理閾値設定.企業CD"
            xStr = xStr & " AND M_業態.業態CD = M_FL管理閾値設定.業態CD"
            xStr = xStr & " AND M_FL管理閾値設定.店舗CD = 0"

            '抽出条件
            xStr = xStr & " where M_業態.企業CD = " & Session("WK_ComCD")

			'閾値設定条件
			xStr = xStr & xWhere_Shikiichi

			'店舗追加条件
			xStr = xStr & xWhere_Tenpo

            xStr = xStr & " group by M_業態.業態CD,M_業態.業態名称,総人件費率,PA人件費率,原価率"

			'閾値設定で全て以外を選択した場合は、該当店舗のデータがあればその業態も条件に関係なく表示する。
            If (agintConfigStatus <> SEARCH_ALL) Then

				'■UNION②
				'店舗の業態データがM_FL管理閾値設定にない場合は業態マスタから名称を取得)
				xStr = xStr & " UNION "
				xStr = xStr & " SELECT M_業態.業態CD,M_業態.業態名称 ,0, null,null,null,null"
				
				'M_店舗
				xStr = xStr & xTenpo_SubQuery
				
				'M_FL管理閾値設定(店舗データ)
				xStr = xStr & " INNER JOIN M_FL管理閾値設定"
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定.企業CD"
				xStr = xStr & " AND M_店舗.店舗CD = M_FL管理閾値設定.店舗CD"
				xStr = xStr & " AND M_FL管理閾値設定.業態CD = 0"

				'M_FL管理閾値設定(業態データ)
				xStr = xStr & " LEFT JOIN M_FL管理閾値設定 M_FL管理閾値設定2 "
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定2.企業CD "
				xStr = xStr & " AND M_店舗.業態CD = M_FL管理閾値設定2.業態CD "
				xStr = xStr & " AND M_FL管理閾値設定2.店舗CD = 0 "

				'M_業態
				xStr = xStr & " LEFT JOIN M_業態"
				xStr = xStr & " ON  M_店舗.企業CD = M_業態.企業CD"
				xStr = xStr & " AND M_店舗.業態CD = M_業態.業態CD"
 
				xStr = xStr & " where exists( "
				
				xStr = xStr & " SELECT M_店舗.業態CD "

				'M_店舗
				xStr = xStr & xTenpo_SubQuery

				'M_業態
				xStr = xStr & " LEFT JOIN M_業態"
				xStr = xStr & " ON  M_店舗.企業CD = M_業態.企業CD"
				xStr = xStr & " AND M_店舗.業態CD = M_業態.業態CD"

				'M_FL管理閾値設定(店舗データ)
				xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定.企業CD"
				xStr = xStr & " AND M_店舗.店舗CD = M_FL管理閾値設定.店舗CD"
				xStr = xStr & " AND M_FL管理閾値設定.業態CD = 0"

				'M_FL管理閾値設定(業態データ)
				xStr = xStr & " LEFT JOIN M_FL管理閾値設定 M_FL管理閾値設定2 "
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定2.企業CD "
				xStr = xStr & " AND M_店舗.業態CD = M_FL管理閾値設定2.業態CD "
				xStr = xStr & " AND M_FL管理閾値設定2.店舗CD = 0 "

				xStr = xStr & " where M_店舗.企業CD = " & Session("WK_ComCD")
				xStr = xStr & " AND M_FL管理閾値設定2.企業CD IS NULL "

				xStr = xStr & xWhere_Shikiichi

				'店舗追加条件
				xStr = xStr & xWhere_Tenpo
			
				xStr = xStr & "  )"

 				xStr = xStr & " and M_店舗.企業CD = " & Session("WK_ComCD") 
				xStr = xStr & " AND M_FL管理閾値設定2.企業CD IS NULL "

				xStr = xStr & xWhere_Shikiichi
				
				'店舗追加条件
				xStr = xStr & xWhere_Tenpo
				
				xStr = xStr & "group by M_業態.業態CD,M_業態.業態名称 "
				
				'■UNION③
				'店舗が条件で該当する場合は、業態は条件に関係なく表示する
				'業態のデータ取得（上記UNION①ですでに該当データあればグループ化される）
				xStr = xStr & " UNION "
				xStr = xStr & " SELECT M_業態.業態CD,M_業態.業態名称,0,null, "
				xStr = xStr & " M_FL管理閾値設定2.総人件費率,"
				xStr = xStr & " M_FL管理閾値設定2.PA人件費率,"
				xStr = xStr & " M_FL管理閾値設定2.原価率 "

				'M_店舗
				xStr = xStr & xTenpo_SubQuery
		
				'M_業態
				xStr = xStr & " LEFT JOIN M_業態"
				xStr = xStr & " ON  M_店舗.企業CD = M_業態.企業CD"
				xStr = xStr & " AND M_店舗.業態CD = M_業態.業態CD"

				'M_FL管理閾値設定(店舗データ)
				xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定.企業CD"
				xStr = xStr & " AND M_店舗.店舗CD = M_FL管理閾値設定.店舗CD"
				xStr = xStr & " AND M_FL管理閾値設定.業態CD = 0"

				'M_FL管理閾値設定(業態データ)
				xStr = xStr & " INNER JOIN M_FL管理閾値設定 M_FL管理閾値設定2 "
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定2.企業CD "
				xStr = xStr & " AND M_店舗.業態CD = M_FL管理閾値設定2.業態CD "
				xStr = xStr & " AND M_FL管理閾値設定2.店舗CD = 0 "
				
				xStr = xStr & " where exists( "
				xStr = xStr & " SELECT M_FL管理閾値設定2.業態CD "
				
				'M_店舗
				xStr = xStr & xTenpo_SubQuery
		
				'M_業態
				xStr = xStr & " LEFT JOIN M_業態"
				xStr = xStr & " ON  M_店舗.企業CD = M_業態.企業CD"
				xStr = xStr & " AND M_店舗.業態CD = M_業態.業態CD"

				'M_FL管理閾値設定(店舗データ)
				xStr = xStr & " LEFT JOIN M_FL管理閾値設定"
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定.企業CD"
				xStr = xStr & " AND M_店舗.店舗CD = M_FL管理閾値設定.店舗CD"
				xStr = xStr & " AND M_FL管理閾値設定.業態CD = 0"

				'M_FL管理閾値設定(業態データ)
				xStr = xStr & " INNER JOIN M_FL管理閾値設定 M_FL管理閾値設定2 "
				xStr = xStr & " ON  M_店舗.企業CD = M_FL管理閾値設定2.企業CD "
				xStr = xStr & " AND M_店舗.業態CD = M_FL管理閾値設定2.業態CD "
				xStr = xStr & " AND M_FL管理閾値設定2.店舗CD = 0 "

				xStr = xStr & " where M_店舗.企業CD = " & Session("WK_ComCD")

				xStr = xStr & xWhere_Shikiichi
            
				'店舗追加条件
				xStr = xStr & xWhere_Tenpo

				xStr = xStr & " group by M_FL管理閾値設定2.業態CD "

				xStr = xStr & "  )"

				xStr = xStr & " and M_業態.企業CD = " & Session("WK_ComCD")

				xStr = xStr & xWhere_Shikiichi

				'店舗追加条件
				xStr = xStr & xWhere_Tenpo
           
           End If
			
            xStr = xStr & " order by 業態CD,店舗CD"

        end if
	
	end if

    '検索データの取得
    agstrResultFlg = cfMkSearchTbl(xStr, agintKensakuHoukou, agintHyoujiKensu, aglngRcdNum, aglngTotalData, agstrTblData, True)
    Select Case agstrResultFlg
    Case SQL_DATA_NONE
    'データ無し処理
        ReDim Preserve agstrTblData(4, 0)
        aglngRcdNum = 0
        aglngTotalData = 1
        agintDataGet = SQL_DATA_NONE
    Case SQL_NG
    'エラー時の処理
        Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Call asSearchErrorHTML(SQL_NG)
        Exit Sub
    End Select

	'結果HTML出力
	Call asSearchResultHTML()
	
end sub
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
'*  更新履歴　		: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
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

	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, true)
	Case SQL_NG,SQL_DATA_NONE
		agstrDetail = "afGetGetsudoStartDate(search_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case Else
		'SQL_SUCCESS
		'月度を検索
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		'基点日取得
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
	End Select
	
End Function
%>
<%
Sub asSearchResultHTML()
'************************************************************************
'*  関数名　　: Sub asSearchResultHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*          　: Rev12.6.19 閾値小数点以下桁数2⇒1に変更 by 西野
'************************************************************************
Dim xHrefS
Dim xHrefS_G
Dim xHrefS_T
Dim xHrefE
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xTotalPage		'総ﾍﾟｰｼﾞ数
Dim xKensu          '総件数(検索結果表示用)
Dim xNowPage		'現在のﾍﾟｰｼﾞ
Dim xIdx			'カウンタ

Dim xGyotaiCd			'業態CD
Dim xGyotaiNm			'業態名
Dim xTenpoCd			'店舗CD
Dim xTenpoNm			'店舗名
Dim xGyotaiDisp			'業態CD
	
Dim xKeyCd
Dim xKeyNm
	
Dim xJinkenhiritsu		'総人件費率
Dim xJinkenhiritsu_pa	'人件費率PA
Dim xGenkaritsu			'原価率

dim xTenpoNone
	
	'ページ判定処理
	'初期設定(次へ・前へ非表示)
	apblnNextBtn="hidden"
	apblnBackBtn="hidden"
	
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="hidden"
		apblnBackBtn="visible"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="visible"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="hidden"
	end select
	
	xTotalPage = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) '総ページ数
	xNowPage   = aglngRcdNum/CInt(agintHyoujiKensu)+1 '現在のページ番号
	
	'表示対象が「企業基本」のみでない場合は、取得データの件数に1をプラス
	'(企業基本の分をデータ件数に入れる)
	if agintDataGet = SQL_DATA_NONE then
		xKensu = aglngTotalData
	else
		xKensu = aglngTotalData + 1
	end if
%>

<div id="divSearchResult">
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="common_search_cell_header" valign="middle">
			<table width="100%">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="140px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearch_DispMaxCnt" value="<% = aglngTotalData %>" />
					<input type="hidden" id="hidSearch_RcdNumber" value="<% = aglngRcdNum %>" />
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnPrevData" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage_S();" style="visibility:<%=apblnBackBtn%>;" />
				</td>
				<td class="common_search_cell_title">
					件数：<strong><% = xKensu %></strong>件（
					<select size="1" id="selSearchGyotaiPage" onchange="asjMovePage_S(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xTotalPage %>
						<option value="<% = xIdx %>" <% If xIdx = xNowPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xTotalPage %>）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnNextData" alt="次のデータ" class="img_button"
					 onclick="asjMoveNextPage_S();" style="visibility:<%=apblnNextBtn%>;" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<!-- 検索結果部 -->
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="60px" />
		<col width="240px"/>
		<col width="80px" />
		<col width="80px" />
		<col />
	</colgroup>
	<tr>
	<% if agintConfigDisp = 1 then %>
	<!--全て -->
		<td class="common_search_cell_header cell_center">店舗CD</td>
		<td class="common_search_cell_header cell_center">店 舗 名 称</td>
	<% else %>
	<!--業態のみ -->
		<td class="common_search_cell_header cell_center">業態CD</td>
		<td class="common_search_cell_header cell_center">業 態 名 称</td>
	<% end if %>
		<td class="common_search_cell_header cell_center">総人件費率</td>
		<td class="common_search_cell_header cell_center">PA人件費率</td>
		<td class="common_search_cell_header cell_center">原価率</td>
	</tr>
	</table>
	
<%  
	xTenpoNone = true

	if (agintConfigDisp = 1) then
	'表示内容：全て
		For xIdx = 0 To UBound(agstrTblData, 2)
		'店舗名
			If (agstrTblData(3, xIdx)) <> "" Then
				xTenpoNone = false
				exit for
			end if
		next
	else
	'表示内容：業態のみ
		For xIdx = 0 To UBound(agstrTblData, 2)
		'業態名
			If (agstrTblData(0,aglngCnt)) <> "" Then
				xTenpoNone = false
				exit for
			end if
		next
	end if

%>	
	
    <div style="width: 597px; height:230px; overflow:auto; padding:0; margin-left:12px; text-align:left;">
      <table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
      <colgroup>
		<% if xTenpoNone then 
		'店舗のデータなし
		%>
			<col width="311px" />
			<col width="80px" />
			<col width="80px" />
			<col />
		<% else 
		'店舗のデータあり
		%>
			<col width="60px" />
			<col width="240px"/>
			<col width="80px" />
			<col width="80px" />
			<col />
		<% end if %>

	  </colgroup>
      <tr>
		<% if xTenpoNone then 
		'店舗のデータなし
		%>
			<td class="common_search_cell_header sub_cell_header2 cell_left">&nbsp;&nbsp;&nbsp;&nbsp;
		<% else 
		'店舗のデータあり
		%>
			<td class="common_search_cell_header sub_cell_header2 cell_left" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;
		<% end if %>	
		
<%

		if (agstrTblData_k(0,0)="") then
			xJinkenhiritsu = ""
		else
			xJinkenhiritsu = FormatNumber(agstrTblData_k(0,0),1)
		end if
		
		if (agstrTblData_k(1,0)="") then
			xJinkenhiritsu_pa = ""
		else
			xJinkenhiritsu_pa = FormatNumber(agstrTblData_k(1,0),1)
		end if
		
		if (agstrTblData_k(2,0)="") then
			xGenkaritsu = ""
		else
			xGenkaritsu = FormatNumber(agstrTblData_k(2,0),1)
		end if

		xHrefS ="<a href=""javascript:frmMeisai.hidGyotaiCd.value='';frmMeisai.hidGyotaiNm.value='';"
		xHrefS = xHrefS & "frmMeisai.hidTenpoCd.value='';frmMeisai.hidTenpoNm.value='';"
		xHrefS =xHrefS & "frmMeisai.hidJinkenhiritsu.value='" & xJinkenhiritsu & "';frmMeisai.hidJinkenhiritsu_pa.value='" & xJinkenhiritsu_pa & "';"
		xHrefS =xHrefS & "frmMeisai.hidGenkaritsu.value='" & xGenkaritsu & "';frmMeisai.hidPhase.value='20';frmMeisai.submit();afSetUpdEna(1);"">"

%>
	  
		  <%=xHrefS%>企業基本設定</a>
		</td>
		<td class="common_search_cell_header sub_cell_header2 cell_right"><%=xJinkenhiritsu%></td>
		<td class="common_search_cell_header sub_cell_header2 cell_right"><%=xJinkenhiritsu_pa%></td>
		<td class="common_search_cell_header sub_cell_header2 cell_right"><%=xGenkaritsu%></td>
      </tr>
<%
	'企業基本設定以外のデータが取得できている場合のみ、ループ
	if agintDataGet <> SQL_DATA_NONE then
	
		aglngCnt = 0
		xGyotaiCd_wk = 0
		xGyotaiDisp = false
		
		Do until aglngCnt > ubound(agstrTblData,2) 
		
		if (agintConfigDisp = 1) and (agintSortOrder = 1) then
		'表示内容:全て/表示順:業態CD
		
			
			xGyotaiCd = cint(agstrTblData(0,aglngCnt))
			xGyotaiNm = agstrTblData(1,aglngCnt)

			xTenpoCd = agstrTblData(2,aglngCnt)
			xTenpoNm = agstrTblData(3,aglngCnt)
			
			if IsNull(agstrTblData(4,aglngCnt)) then
				xJinkenhiritsu = ""
			else
				xJinkenhiritsu = FormatNumber(agstrTblData(4,aglngCnt),1)
			end if
			
			if IsNull(agstrTblData(5,aglngCnt)) then
				xJinkenhiritsu_pa = ""
			else
				xJinkenhiritsu_pa = FormatNumber(agstrTblData(5,aglngCnt),1)
			end if
			
			if IsNull(agstrTblData(6,aglngCnt)) then
				xGenkaritsu = ""
			else
				xGenkaritsu = FormatNumber(agstrTblData(6,aglngCnt),1)
			end if
		
			xHrefS_G ="<a href=""javascript:frmMeisai.hidGyotaiCd.value='" & xGyotaiCd & "';frmMeisai.hidGyotaiNm.value='" & xGyotaiNm & "';"
			xHrefS_G = xHrefS_G & "frmMeisai.hidTenpoCd.value='';frmMeisai.hidTenpoNm.value='';"
			xHrefS_G = xHrefS_G & "frmMeisai.hidJinkenhiritsu.value='" & xJinkenhiritsu & "';frmMeisai.hidJinkenhiritsu_pa.value='" & xJinkenhiritsu_pa & "';"
			xHrefS_G = xHrefS_G & "frmMeisai.hidGenkaritsu.value='" & xGenkaritsu & "';frmMeisai.hidPhase.value='20';frmMeisai.submit();afSetUpdEna(1);"">"

			xHrefS_T ="<a href=""javascript:frmMeisai.hidGyotaiCd.value='';frmMeisai.hidGyotaiNm.value='';"
			xHrefS_T = xHrefS_T & "frmMeisai.hidTenpoCd.value='" & xTenpoCd & "';frmMeisai.hidTenpoNm.value='" & xTenpoNm & "';"
			xHrefS_T = xHrefS_T & "frmMeisai.hidJinkenhiritsu.value='" & xJinkenhiritsu & "';frmMeisai.hidJinkenhiritsu_pa.value='" & xJinkenhiritsu_pa & "';"
			xHrefS_T = xHrefS_T & "frmMeisai.hidGenkaritsu.value='" & xGenkaritsu & "';frmMeisai.hidPhase.value='20';frmMeisai.submit();afSetUpdEna(1);"">"
			
			xHrefE="</a>"
		
			if (xTenpoCd = "0") then
%>
				<!-- 業態名 -->
				<tr>
				<% if xTenpoNone then 
				'店舗のデータなし
				%>
					<td class="common_search_cell_header sub_cell_header3 cell_left">&nbsp;&nbsp;&nbsp;&nbsp;
				<% else 
				'店舗のデータあり
				%>
					<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;
				<% end if %>				
					
					<%=xHrefS_G%><% = xGyotaiNm %><%=xHrefE%>
					</td>
					<!-- 総人件費率 -->
					<td class="common_search_cell_header sub_cell_header3 cell_right"><% = xJinkenhiritsu %></td>
					<!-- PA人件費率 -->
					<td class="common_search_cell_header sub_cell_header3 cell_right"><% = xJinkenhiritsu_pa %></td>
					<!-- 原価率 -->
					<td class="common_search_cell_header sub_cell_header3 cell_right"><% = xGenkaritsu %></td>				
				</tr>
<% 	
			else
%>
			<tr>
			
				<!-- CD -->
				<td class="sub_cell_field cell_right">
				<!-- 店舗 -->
					<%=xHrefS_T%><% = xTenpoCd %><%=xHrefE%>
				</td>
				<!-- 名称 -->
				<td class="sub_cell_field cell_left">
					<%=xHrefS_T%><% = xTenpoNm %><%=xHrefE%>
				</td>
				<!-- 総人件費率 -->
				<td class="sub_cell_field cell_right"><% = xJinkenhiritsu %></td>
				<!-- PA人件費率 -->
				<td class="sub_cell_field cell_right"><% = xJinkenhiritsu_pa %></td>
				<!-- 原価率 -->
				<td class="sub_cell_field cell_right"><% = xGenkaritsu %></td>
			</tr>			
			
<%			
			end if
		else
		
			if (agintConfigDisp = 1) then
			'表示内容:全て/表示順:店舗CD
			
				xGyotaiCd = ""
				xGyotaiNm = ""
				xTenpoCd = agstrTblData(2,aglngCnt)
				xTenpoNm = agstrTblData(3,aglngCnt)
				
				if IsNull(agstrTblData(4,aglngCnt)) then
					xJinkenhiritsu = ""
				else
					xJinkenhiritsu = FormatNumber(agstrTblData(4,aglngCnt),1)
				end if				

				if IsNull(agstrTblData(5,aglngCnt)) then
					xJinkenhiritsu_pa = ""
				else
					xJinkenhiritsu_pa = FormatNumber(agstrTblData(5,aglngCnt),1)
				end if	
				
				if IsNull(agstrTblData(6,aglngCnt)) then
					xGenkaritsu = ""
				else
					xGenkaritsu = FormatNumber(agstrTblData(6,aglngCnt),1)
				end if									

				xKeyCd = xTenpoCd
				xKeyNm = xTenpoNm			
			else
			'表示内容:業態のみ/表示順:業態CD
			
				xGyotaiCd = agstrTblData(0,aglngCnt)
				xGyotaiNm = agstrTblData(1,aglngCnt)
				xTenpoCd = ""
				xTenpoNm = ""
				
				if IsNull(agstrTblData(2,aglngCnt)) then
					xJinkenhiritsu = ""
				else
					xJinkenhiritsu = FormatNumber(agstrTblData(2,aglngCnt),1)
				end if				

				if IsNull(agstrTblData(3,aglngCnt)) then
					xJinkenhiritsu_pa = ""
				else
					xJinkenhiritsu_pa = FormatNumber(agstrTblData(3,aglngCnt),1)
				end if	
				
				if IsNull(agstrTblData(4,aglngCnt)) then
					xGenkaritsu = ""
				else
					xGenkaritsu = FormatNumber(agstrTblData(4,aglngCnt),1)
				end if									

				xKeyCd = xGyotaiCd
				xKeyNm = xGyotaiNm
			
			end if
			
			xHrefS ="<a href=""javascript:frmMeisai.hidGyotaiCd.value='" & xGyotaiCd & "';frmMeisai.hidGyotaiNm.value='" & xGyotaiNm & "';"
			xHrefS = xHrefS & "frmMeisai.hidTenpoCd.value='" & xTenpoCd & "';frmMeisai.hidTenpoNm.value='" & xTenpoNm & "';"
			xHrefS = xHrefS & "frmMeisai.hidJinkenhiritsu.value='" & xJinkenhiritsu & "';frmMeisai.hidJinkenhiritsu_pa.value='" & xJinkenhiritsu_pa & "';"
			xHrefS = xHrefS & "frmMeisai.hidGenkaritsu.value='" & xGenkaritsu & "';frmMeisai.hidPhase.value='20';frmMeisai.submit();afSetUpdEna(1);"">"
		
			xHrefE="</a>"
		
%>
			<tr>
			<%	if (agintConfigDisp = 1) then
				'店舗
					xKeyCd = xTenpoCd
					xKeyNm = xTenpoNm
				else
				'業態
					xKeyCd = xGyotaiCd
					xKeyNm = xGyotaiNm
				end if
			%>
				
				<!-- CD -->
				<td class="sub_cell_field cell_right">
					<%=xHrefS%><% = xKeyCd %><%=xHrefE%>	
				</td>
				<!-- 名称 -->
				<td class="sub_cell_field cell_left">
					<%=xHrefS%><% = xKeyNm %><%=xHrefE%>
				</td>				

				<!-- 総人件費率 -->
				<td class="sub_cell_field cell_right"><% = xJinkenhiritsu %></td>
				<!-- PA人件費率 -->
				<td class="sub_cell_field cell_right"><% = xJinkenhiritsu_pa %></td>
				<!-- 原価率 -->
				<td class="sub_cell_field cell_right"><% = xGenkaritsu %></td>
			</tr>
		
		<%end if%>
<%			
		'カウンタアップ
		aglngCnt = aglngCnt + 1
		
		Loop 
	end if %>
	</table>
  </div>

</div>
<%
end sub
%>

<%
Sub asSearchErrorHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asSearchErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成(エラー時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim apstrMsg '表示ﾒｯｾｰｼﾞ

  select case apintMsgCd
	case SQL_DATA_NONE
		apstrMsg = Replace(MSG_INF005,"{0}","業態")
	case SQL_NG
		apstrMsg = MSG_ERR001
	end select
%>

  <div id="divSearchResult">
	<table width="580px" class="tbl_cener">
	  <tr>
	    <td width="90%" height="50px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = apstrMsg %></span>
		</td>
	  </tr>
	</table>
  </div>
<%
end sub
%>