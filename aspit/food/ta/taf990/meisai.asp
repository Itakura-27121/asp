<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim apExistMeisaiFearFlg
Dim apExistMeisaiFlg

Function afMeisaiMain()
'************************************************************************
'*  関数名　　　: Function afMeisaiMain()
'*  機能概要　　: 明細部データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************

	afMeisaiMain = False

	'引数のセット
	'選択店舗CDの取得
	If Not afGetTenpoCd() Then Exit Function
	
	'入力制御要否を取得
	apblnInputControl = False
	If Cstr(Session("wk_ComType")) <> Cstr(CON_HONBU) Then
		'店舗の時のみチェック
		If cfIsInputControl(aplngKigyoCd , apstrSelUriage , False) = True Then
			'制御有り
			apblnInputControl = True
		End If
	End If

    '日報情報を取得
    If Not afGetNippouJouhou() Then
        Exit Function
    End If

    '記入者名リストを取得
    If Not afGetKinyushameiList() Then
        Exit Function
    End If

    'A_営業日報入力を取得
    If Not afGetA_EigyouNippouNyuryoku() Then
        Exit Function
    End If

	afMeisaiMain = True

End Function

Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CD・店舗名称を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD , 表示名称"
	xSql = xSql & "  FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示店舗区分 = 0"
	xSql = xSql & "   AND 表示企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 IN (" & aplngSelIndx & ")"
	xSql = xSql & "   AND 表示切替日 >= '" & apstrKitenDay & "'"

	'店舗CDデータ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetTenpoCd", "meisai.asp", xSql, "")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_SUCCESS
			aplngSelTenpo     = xData(0,0)
			apstrSelTenpoName = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function

Function afGetNippouJouhou()
'************************************************************************
'*  関数名　　　: afGetNippouJouhou
'*  機能概要　　: 日報情報を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetNippouJouhou = False

    '日報情報オブジェクト生成
    Set apObjNippouJouhou = New NippouJouhou

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    CASE M.分析金額  "
    xSql = xSql & "        WHEN 0 THEN A.総売上 + A.消費税  "
    xSql = xSql & "        WHEN 1 THEN A.総売上  "
    xSql = xSql & "        WHEN 2 THEN A.純売上 + A.消費税  "
    xSql = xSql & "        WHEN 3 THEN A.純売上  "
    xSql = xSql & "    END AS 売上金額 "
    xSql = xSql & "    , A.客数  "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_日別売上F AS A  "
    xSql = xSql & "    LEFT JOIN M_売上基本 AS M  "
    xSql = xSql & "        ON A.企業CD = M.企業CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    A.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND A.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND A.売上日 = '" & apstrSelUriage & "'"

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetNippouJouhou", "meisai.asp", xSql, "")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apObjNippouJouhou.UriageKingaku = ""
            apObjNippouJouhou.Kyakusu = ""
		Case SQL_SUCCESS
            apObjNippouJouhou.UriageKingaku = xData(0,0)
            apObjNippouJouhou.Kyakusu       = xData(1,0)
	End Select

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    SUM(B.実労働時間) AS 労働時間 "
    xSql = xSql & "FROM "
    xSql = xSql & "    B_日別実働時間F AS B "
    xSql = xSql & "WHERE "
    xSql = xSql & "    B.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND B.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND B.年月日 = '" & apstrSelUriage & "'"

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetNippouJouhou", "meisai.asp", xSql, "")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apObjNippouJouhou.RoudouJikan = ""
		Case SQL_SUCCESS
            apObjNippouJouhou.RoudouJikan = xData(0,0)
	End Select

	afGetNippouJouhou = True

End Function

Function afGetKinyushameiList()
'************************************************************************
'*  関数名　　　: afGetKinyushameiList
'*  機能概要　　: 記入者名リストを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afGetKinyushameiList = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      0  AS 社員CD "
    xSql = xSql & "    , '' AS 氏名  "
    xSql = xSql & "UNION  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.社員CD "
    xSql = xSql & "    , M.氏名  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_社員 M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND M.入社年月日 <= '" & apstrSelUriage & "'"
    xSql = xSql & "    AND M.退社年月日 >= '" & apstrSelUriage & "'"
    xSql = xSql & "    AND CASE  "
    xSql = xSql & "        WHEN M.新店舗開始日 <= '" & apstrSelUriage & "'"
    xSql = xSql & "        THEN M.新店舗CD  "
    xSql = xSql & "        ELSE M.店舗CD  "
    Select Case Cstr(Session("wk_ComType"))
    Case CON_HONBU
        xSql = xSql & "        END IN (" & aplngTenpoCd & ", " & aplngSelTenpo & ") "
    Case CON_TENPO
        xSql = xSql & "        END = " & aplngTenpoCd & " "
    End Select
    xSql = xSql & "UNION  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      HF.記入者CD "
    xSql = xSql & "    , HF.記入者名  "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_営業日報入力HF HF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    HF.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND HF.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND HF.売上日 = '" & apstrSelUriage & "' "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    社員CD "

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetKinyushameiList", "meisai.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apObjKinyushamei.ShainCode = ""
            apObjKinyushamei.Simei = ""
			Exit Function
		Case SQL_SUCCESS
			Redim Preserve apObjKinyushamei(Ubound(xData,2))
			For xIdx = 0 To Ubound(xData,2)
                '記入者名オブジェクト生成
                Set apObjKinyushamei(xIdx) = New Kinyushamei
                apObjKinyushamei(xIdx).ShainCode = xData(0,xIdx)    '社員CD
                apObjKinyushamei(xIdx).Simei     = xData(1,xIdx)    '氏名
			Next
	End Select

	afGetKinyushameiList = True

End Function

Function afGetA_EigyouNippouNyuryoku()
'************************************************************************
'*  関数名　　　: afGetA_EigyouNippouNyuryoku
'*  機能概要　　: A_営業日報入力を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
	afGetA_EigyouNippouNyuryoku = False

    'A_営業日報入力HFを取得
    If Not afGetA_EigyouNippouNyuryokuHF() Then
        Exit Function
    End If

	afGetA_EigyouNippouNyuryoku = True

End Function

Function afGetA_EigyouNippouNyuryokuHF()
'************************************************************************
'*  関数名　　　: afGetA_EigyouNippouNyuryokuHF
'*  機能概要　　: A_営業日報入力HFを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetA_EigyouNippouNyuryokuHF = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      HF.記入者CD "
    xSql = xSql & "    , HF.記入者名 "
    xSql = xSql & "    , HF.廃棄金額 "
    xSql = xSql & "    , HF.計画TR時間 "
    xSql = xSql & "    , HF.TR時間 "
    xSql = xSql & "    , HF.電気メーター "
    xSql = xSql & "    , HF.電気使用量 "
    xSql = xSql & "    , HF.電気単価 "
    xSql = xSql & "    , HF.電気金額 "
    xSql = xSql & "    , HF.ガスメーター "
    xSql = xSql & "    , HF.ガス使用量 "
    xSql = xSql & "    , HF.ガス単価 "
    xSql = xSql & "    , HF.ガス金額 "
    xSql = xSql & "    , HF.水道メーター "
    xSql = xSql & "    , HF.水道使用量 "
    xSql = xSql & "    , HF.水道単価 "
    xSql = xSql & "    , HF.水道金額 "
    xSql = xSql & "    , HF.特殊行事 "
    xSql = xSql & "    , HF.QSC "
    xSql = xSql & "    , HF.オペレーション "
    xSql = xSql & "    , HF.お客様の声 "
    xSql = xSql & "    , HF.トレーニング "
    xSql = xSql & "    , HF.気付いたこと "
    xSql = xSql & "    , PREV.電気メーター AS 前回電気メーター "
    xSql = xSql & "    , PREV.ガスメーター AS 前回ガスメーター "
    xSql = xSql & "    , PREV.水道メーター AS 前回水道メーター  "
    xSql = xSql & "    , PREV.電気単価     AS 前回電気単価 "
    xSql = xSql & "    , PREV.ガス単価     AS 前回ガス単価 "
    xSql = xSql & "    , PREV.水道単価     AS 前回水道単価 "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_営業日報入力HF AS HF  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT TOP 1 "
    xSql = xSql & "              企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , '" & apstrSelUriage & "' AS 売上日 "
    xSql = xSql & "            , 売上日 AS 並び替え用売上日 "
    xSql = xSql & "            , 電気メーター "
    xSql = xSql & "            , 電気単価 "
    xSql = xSql & "            , ガスメーター "
    xSql = xSql & "            , ガス単価 "
    xSql = xSql & "            , 水道メーター  "
    xSql = xSql & "            , 水道単価  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            A_営業日報入力HF  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = " & aplngKigyoCd
    xSql = xSql & "            AND 店舗CD = " & aplngSelTenpo
    xSql = xSql & "            AND 売上日 < '" & apstrSelUriage & "'"
    xSql = xSql & "            AND (電気メーター > 0 OR ガスメーター > 0 OR 水道メーター > 0) "
    xSql = xSql & "        ORDER BY "
    xSql = xSql & "            並び替え用売上日 DESC "
    xSql = xSql & "    ) AS PREV  "
    xSql = xSql & "        ON PREV.企業CD = HF.企業CD  "
    xSql = xSql & "        AND PREV.店舗CD = HF.店舗CD  "
    xSql = xSql & "        AND PREV.売上日 = HF.売上日  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    HF.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND HF.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND HF.売上日 = '" & apstrSelUriage & "'"

    'A_営業日報入力HFオブジェクト生成
    Set apObjA_EigyouNippouNyuryokuHF = New A_EigyouNippouNyuryokuHF
    apblnDataExistFlg = False	'データ無しモード

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_SUCCESS
	        apblnDataExistFlg = True	'データ有りモード
            With apObjA_EigyouNippouNyuryokuHF
                .KinyushaCD			= xData( 0,0)    '記入者CD
                .Kinyushamei		= xData( 1,0)    '記入者名
                .HaikiKingaku		= xData( 2,0)    '廃棄金額
                .KeikakuTRjikan		= xData( 3,0)    '計画TR時間
                .TRjikan			= xData( 4,0)    'TR時間
                .DenkiMeter			= xData( 5,0)    '電気メーター
                .DenkiSiyouryou		= xData( 6,0)    '電気使用量
                '単価が空の時、前回単価をセット
                If Len(xData( 7,0)) Then
                    .DenkiTanka			= xData( 7,0)    '電気単価
                Else
                    .DenkiTanka			= xData(26,0)    '電気単価
                End If
                .DenkiKingaku		= xData( 8,0)    '電気金額
                .GasMeter			= xData( 9,0)    'ガスメーター
                .GasSiyouryou		= xData(10,0)    'ガス使用量
                '単価が空の時、前回単価をセット
                If Len(xData(11,0)) Then
                    .GasTanka			= xData(11,0)    'ガス単価
                Else
                    .GasTanka			= xData(27,0)    'ガス単価
                End If
                .GasKingaku			= xData(12,0)    'ガス金額
                .SuidouMeter		= xData(13,0)    '水道メーター
                .SuidouSiyouryou	= xData(14,0)    '水道使用量
                '単価が空の時、前回単価をセット
                If Len(xData(15,0)) Then
                    .SuidouTanka		= xData(15,0)    '水道単価
                Else
                    .SuidouTanka		= xData(28,0)    '水道単価
                End If
                .SuidouKingaku		= xData(16,0)    '水道金額
                .TokushGyouji		= xData(17,0)    '特殊行事
                .QSC				= xData(18,0)    'QSC
                .Operation			= xData(19,0)    'オペレーション
                .OkyakusamanoKoe	= xData(20,0)    'お客様の声
                .Training			= xData(21,0)    'トレーニング
                .Kiduitakoto		= xData(22,0)    '気付いたこと
                .DenkiMeter_Zenkai	= xData(23,0)    '電気メーター_前回
                .GasMeter_Zenkai	= xData(24,0)    'ガスメーター_前回
                .SuidouMeter_Zenkai	= xData(25,0)    '水道メーター_前回
            End With
		Case SQL_DATA_NONE
            'データ無しの場合
            '電気・ガス・水道のデータのうち、一つ以上メーターが0より大きい日で直近の日のデータを取得
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      HF.電気メーター "
            xSql = xSql & "    , HF.電気単価 "
            xSql = xSql & "    , HF.ガスメーター "
            xSql = xSql & "    , HF.ガス単価 "
            xSql = xSql & "    , HF.水道メーター "
            xSql = xSql & "    , HF.水道単価 "
            xSql = xSql & "FROM "
            xSql = xSql & "    A_営業日報入力HF AS HF  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    HF.企業CD = " & aplngKigyoCd
            xSql = xSql & "    AND HF.店舗CD = " & aplngSelTenpo
            xSql = xSql & "    AND HF.売上日 = (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              MAX(PREV.売上日) AS 売上日  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            A_営業日報入力HF AS PREV  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            PREV.企業CD = " & aplngKigyoCd
            xSql = xSql & "            AND PREV.店舗CD = " & aplngSelTenpo
            xSql = xSql & "            AND PREV.売上日 < '" & apstrSelUriage & "'"
            xSql = xSql & "            AND (PREV.電気メーター > 0 OR PREV.ガスメーター > 0 OR PREV.水道メーター > 0) "
            xSql = xSql & "    )  "

	        Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		        Case SQL_NG
		        'エラー
                    Call asOutputLogTxt("afGetA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
			        apintErrCd = P_CON_ERR_DATABASE_ERROR
			        Exit Function
		        Case SQL_SUCCESS
                    With apObjA_EigyouNippouNyuryokuHF
                        .HaikiKingaku       = 0              '廃棄金額
                        .KeikakuTRjikan     = 0              '計画TR時間
                        .TRjikan            = 0              'TR時間
                        .DenkiMeter_Zenkai	= xData( 0,0)    '電気メーター
                        .DenkiTanka			= xData( 1,0)    '電気単価
                        .GasMeter_Zenkai	= xData( 2,0)    'ガスメーター
                        .GasTanka			= xData( 3,0)    'ガス単価
                        .SuidouMeter_Zenkai	= xData( 4,0)    '水道メーター
                        .SuidouTanka		= xData( 5,0)    '水道単価
                    End With
		        Case SQL_DATA_NONE
	        End Select
	End Select

    '光熱費の最大値を取得
    xSql = ""
    xSql = xSql & "SELECT TOP 1  "
    xSql = xSql & "      MNT.電気メーター最大値 "
    xSql = xSql & "    , MNT.ガスメーター最大値 "
    xSql = xSql & "    , MNT.水道メーター最大値  "
    xSql = xSql & "FROM "
    xSql = xSql & "    MNT_光熱費管理 AS MNT  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND MNT.店舗CD IN (0, " & aplngSelTenpo & ")  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    MNT.店舗CD DESC "

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afGetA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_MNT_NODATA
			Exit Function
		Case SQL_SUCCESS
            With apObjA_EigyouNippouNyuryokuHF
                .DenkiMeter_Max	    = xData( 0,0)    '電気メーター最大値
                .GasMeter_Max	    = xData( 1,0)    'ガスメーター最大値
                .SuidouMeter_Max	= xData( 2,0)    '水道メーター最大値
            End With
	End Select

	afGetA_EigyouNippouNyuryokuHF = True

End Function

Sub asMakeMeisaiHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeMeisaiHtml()
'*  機能概要　　: 明細を表示
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    Const CON_COMMENT_COLS = 92 '日報コメントテキストエリア幅
    Const CON_COMMENT_ROWS = 5      '日報コメントテキストエリア行数
    Dim xIdx

%>
<!-- タイトル部 -->
<div class="divKensakuJyoken">
	<table>
		<tr>
			<td nowrap class="cell_left">売上日&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">
				<% = Left(apstrSelUriage,4) %>年&nbsp;
				<% = Mid(apstrSelUriage,6,2) %>月&nbsp;
				<% = Right(apstrSelUriage,2) %>日&nbsp;
				(<% = WeekDayName(Weekday(apstrSelUriage),True) %>)</td>
<%	If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
			<td nowrap class="cell_left" style="padding-left:35px;">店舗名&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">&nbsp;<% = apstrSelTenpoName %></td>
<%	End If%>
		</tr>
	</table>
</div>
<br>

<!-- 入力部 -->
<form id="idFrmMeisai" name="frmMeisai" method="post" action="default.asp" target="_self" onsubmit="return false">
    <table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
	    <table class="tbl_radius tbl_border">
        	<colgroup>
		        <col width="80">
		        <col width="190">
		        <col width="120">
		        <col width="80">
	        </colgroup>
	        <tr>
		        <td nowrap class="cell_header cell_left" rowspan="2">日報情報</td>
		        <td nowrap class="cell_header cell_center">売上金額</td>
		        <td nowrap class="cell_header cell_center">客数</td>
		        <td nowrap class="cell_header cell_center">労働時間</td>
	        </tr>
	        <tr>
                <%If apObjNippouJouhou.UriageKingaku = "" Then %>
                    <!--売上金額と客数の部分にエラーメッセージ-->
		            <td nowrap class="cell_field cell_right" colspan="2" style="height:40">サーバー上にまだ売上データは取り込まれておりません。<br/>（反映まで時間がかかる場合がございます）</td>
                <%Else %>
                    <!--売上金額-->
		            <td nowrap class="cell_field cell_right">
                        <span id="idUriageKingaku"><%=apObjNippouJouhou.UriageKingaku %></span> 円</td>
                    <!--客数-->
		            <td nowrap class="cell_field cell_right"><span class="CanmaFormat_span"><%=apObjNippouJouhou.Kyakusu %></span> 人</td>
                <%End If %>
                <!--労働時間-->
		        <td nowrap class="cell_field cell_right"><span class="CanmaFormat_span"><%=apObjNippouJouhou.RoudouJikan %></span> Ｈ</td>
	        </tr>
        </table>
        <br />
	    <table class="tbl_radius tbl_border">
        	<colgroup>
		        <col width="80">
		        <col width="330">
	        </colgroup>
	        <tr>
		        <td nowrap class="cell_header cell_left">記入者名</td>
		        <td nowrap class="cell_field cell_left">
                    <select name="selKinyushamei" id="idselKinyushamei" style="width:100%;">
                        <%For xIdx = 0 To Ubound(apObjKinyushamei) %>
                            <%If CLng(apObjKinyushamei(xIdx).ShainCode) = CLng(apObjA_EigyouNippouNyuryokuHF.KinyushaCD) Then%>
                                <option value="<%=apObjKinyushamei(xIdx).ShainCode %>" selected><%=apObjKinyushamei(xIdx).Simei %></option>
                            <%Else%>
                                <option value="<%=apObjKinyushamei(xIdx).ShainCode %>"><%=apObjKinyushamei(xIdx).Simei %></option>
                            <%End If%>
                        <%Next%>
                    </select>
                    <input type=hidden name=hidKinyushamei id=idhidKinyushamei />
                </td>
	        </tr>
        </table>
        <br />
	    <table class="tbl_radius tbl_border">
        	<colgroup>
		        <col width="80">
		        <col width="110">
	        </colgroup>

            <!--廃棄金額-->
	        <tr>
		        <td nowrap class="cell_header cell_left">廃棄金額</td>
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtHaikiKingaku" maxlength="11" class="txtNum11 CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuHF.HaikiKingaku %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		        </td>
	        </tr>
            <!--計画TR時間-->
	        <tr>
		        <td nowrap class="cell_header cell_left">計画TR時間</td>
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtKeikakuTRjikan" maxlength="6" class="txtNum6 CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuHF.KeikakuTRjikan %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;Ｈ
		        </td>
	        </tr>
            <!--TR時間-->
	        <tr>
		        <td nowrap class="cell_header cell_left">TR時間</td>
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtTRjikan" maxlength="6" class="txtNum6 CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuHF.TRjikan %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;Ｈ
		        </td>
	        </tr>
        </table>
        <br />
<!--複写日-->
	    <table class="tbl_radius tbl_border" align="right">
	        <tr>
		        <td nowrap class="cell_header cell_center">複写日</td>
		        <td nowrap class="cell_field cell_left">
                    <select name="selFukushabi_Year" id="idselFukushabi_Year" class="selNum4" onchange="afAfterChangeFukushabi();">
			            <option value=''></option>
                        <%For xIdx = Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT To Cint(Left(apstrDateGetsudoTo,4))%>
                            <option value='<% = xIdx %>'><%=xIdx%></option>
                        <%Next%>
                    </select>
                    年
                    <select name="selFukushabi_Month" id="idselFukushabi_Month" class="selNum2" onchange="afAfterChangeFukushabi();">
			            <option value=''></option>
		                <%For xIdx = 1 To 12%>
			                <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
		                <%Next%>
                    </select>
                    月
                    <select name="selFukushabi_Day" id="idselFukushabi_Day" class="selNum2" onchange="afAfterChangeFukushabi();">
			            <option value=''></option>
		                <%For xIdx = 1 To 31%>
			                <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
		                <%Next%>
                    </select>
                    日&nbsp;
			        <font id='idFukushabi_Youbi'></font>&nbsp;&nbsp;
                    <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
			            <img id="idFukushabi_Calender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idselFukushabi_Year','idselFukushabi_Month','idselFukushabi_Day','複写日','',afAfterChangeFukushabi,'<%= Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) %>',document.body.scrollTop+this.getBoundingClientRect().top,document.body.scrollLeft+this.getBoundingClientRect().left);">
                    <%Else%>
			            <img id="idFukushabi_Calender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idselFukushabi_Year','idselFukushabi_Month','idselFukushabi_Day','複写日','',afAfterChangeFukushabi,'<%= Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) %>');">
                    <%End If%>
			        <img src="<%=G_CON_IMG_BTN_COPY_SHORT_OFF%>" alt="複写" class="point" id="imgCopy">
                    <div id="divControlFukushaButton"></div>
                </td>
	        </tr>
        </table>
        <br />
        <br />
        <br />

        <!--明細エリア-->
        <div id="divMeisaiMF"></div>
        <br />

        <!--電気・ガス・水道-->
	    <table class="tbl_radius tbl_border" width="90%">
        	<colgroup>
		        <col width="10%">
		        <col width="20%">
		        <col width="10%">
		        <col width="20%">
		        <col width="10%">
		        <col width="20%">
	        </colgroup>
            <input type=hidden id="idDenkiMeter_Max" value="<%=apObjA_EigyouNippouNyuryokuHF.DenkiMeter_Max %>"/>
            <input type=hidden id="idGasMeter_Max" value="<%=apObjA_EigyouNippouNyuryokuHF.GasMeter_Max %>"/>
            <input type=hidden id="idSuidouMeter_Max" value="<%=apObjA_EigyouNippouNyuryokuHF.SuidouMeter_Max %>"/>
            <tr>
		        <td nowrap class="cell_header cell_center">項目</td>
		        <td nowrap class="cell_header cell_center">前回メーター</td>
		        <td nowrap class="cell_header cell_center">今回メーター</td>
		        <td nowrap class="cell_header cell_center">使用量</td>
		        <td nowrap class="cell_header cell_center">単価</td>
		        <td nowrap class="cell_header cell_center">金額</td>
            </tr>
            <!--電気-->
	        <tr>
		        <td nowrap class="cell_header cell_left">電気</td>
                <!--前回メーター-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idDenkiMeter_Zenkai"><%=apObjA_EigyouNippouNyuryokuHF.DenkiMeter_Zenkai %></span>&nbsp;&nbsp;Kw
		        </td>
                <!--今回メーター-->
		        <td nowrap class="cell_field cell_left">
			        <input type="text" name="txtDenkiMeter" id="idDenkiMeter" class="CalcDenki txtNum13 CanmaFormat" maxlength="13" value="<%=apObjA_EigyouNippouNyuryokuHF.DenkiMeter %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;Kw
		        </td>
                <!--使用量-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idDenkiSiyouryou" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.DenkiSiyouryou %></span>&nbsp;&nbsp;Kw
                    <input type=hidden name=hidDenkiSiyouryou id="idhidDenkiSiyouryou" value="<%=apObjA_EigyouNippouNyuryokuHF.DenkiSiyouryou %>"/>
		        </td>
                <!--単価-->
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtDenkiTanka" id="idDenkiTanka" class="CalcDenki txtNum10 CanmaFormat" maxlength="10" value="<%=apObjA_EigyouNippouNyuryokuHF.DenkiTanka %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		        </td>
                <!--金額-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idDenkiKingaku" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.DenkiKingaku %></span>&nbsp;&nbsp;円
                    <input type=hidden name=hidDenkiKingaku id="idhidDenkiKingaku" value="<%=apObjA_EigyouNippouNyuryokuHF.DenkiKingaku %>"/>
		        </td>
	        </tr>
            <!--ガス-->
	        <tr>
		        <td nowrap class="cell_header cell_left">ガス</td>
                <!--前回メーター-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idGasMeter_Zenkai"><%=apObjA_EigyouNippouNyuryokuHF.GasMeter_Zenkai %></span>&nbsp;&nbsp;m
		        </td>
                <!--今回メーター-->
		        <td nowrap class="cell_field cell_left">
			        <input type="text" name="txtGasMeter" id="idGasMeter" class="CalcGas txtNum13 CanmaFormat" maxlength="13" value="<%=apObjA_EigyouNippouNyuryokuHF.GasMeter %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;m
		        </td>
                <!--使用量-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idGasSiyouryou" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.GasSiyouryou %></span>&nbsp;&nbsp;m
                    <input type=hidden name=hidGasSiyouryou id="idhidGasSiyouryou" value="<%=apObjA_EigyouNippouNyuryokuHF.GasSiyouryou %>"/>
		        </td>
                <!--単価-->
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtGasTanka" id="idGasTanka" class="CalcGas txtNum10 CanmaFormat" maxlength="10" value="<%=apObjA_EigyouNippouNyuryokuHF.GasTanka %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		        </td>
                <!--金額-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idGasKingaku" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.GasKingaku %></span>&nbsp;&nbsp;円
                    <input type=hidden name=hidGasKingaku id="idhidGasKingaku" value="<%=apObjA_EigyouNippouNyuryokuHF.GasKingaku %>"/>
		        </td>
	        </tr>
            <!--水道-->
	        <tr>
		        <td nowrap class="cell_header cell_left">水道</td>
                <!--前回メーター-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idSuidouMeter_Zenkai"><%=apObjA_EigyouNippouNyuryokuHF.SuidouMeter_Zenkai %></span>&nbsp;&nbsp;m
		        </td>
                <!--今回メーター-->
		        <td nowrap class="cell_field cell_left">
			        <input type="text" name="txtSuidouMeter" id="idSuidouMeter" class="CalcSuidou txtNum13 CanmaFormat" maxlength="13" value="<%=apObjA_EigyouNippouNyuryokuHF.SuidouMeter %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;m
		        </td>
                <!--使用量-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idSuidouSiyouryou" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.SuidouSiyouryou %></span>&nbsp;&nbsp;m
                    <input type=hidden name=hidSuidouSiyouryou id="idhidSuidouSiyouryou" value="<%=apObjA_EigyouNippouNyuryokuHF.SuidouSiyouryou %>"/>
		        </td>
                <!--単価-->
		        <td nowrap class="cell_field cell_right">
			        <input type="text" name="txtSuidouTanka" id="idSuidouTanka" class="CalcSuidou txtNum10 CanmaFormat" maxlength="10" value="<%=apObjA_EigyouNippouNyuryokuHF.SuidouTanka %>"
			         onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		        </td>
                <!--金額-->
		        <td nowrap class="cell_field cell_right">
			        <span id="idSuidouKingaku" class="CanmaFormat_span"><%=apObjA_EigyouNippouNyuryokuHF.SuidouKingaku %></span>&nbsp;&nbsp;円
                    <input type=hidden name=hidSuidouKingaku id="idhidSuidouKingaku" value="<%=apObjA_EigyouNippouNyuryokuHF.SuidouKingaku %>"/>
		        </td>
	        </tr>
        </table>
        <br />

        <!--特殊行事-->
	    <table class="tbl_radius tbl_border">
	        <tr>
		        <td nowrap class="cell_header cell_left">特殊行事</td>
		        <td nowrap class="cell_field cell_right" width="100%">
			        <input type="text" name="txtTokushuGyouji" maxlength="100" class="txt_100per" onkeydown="if(event.keyCode==13){afEnterToTab(this)};" value="<%=apObjA_EigyouNippouNyuryokuHF.TokushGyouji %>" />
		        </td>
	        </tr>
        </table>
        <br />

        <!--日報コメント-->
	    <table class="tbl_radius tbl_border">
	        <tr>
		        <td nowrap class="cell_header cell_left" colspan="2">日報コメント(各全角500文字以内)</td>
	        </tr>
	        <tr>
                <!--QSC-->
		        <td nowrap class="cell_header cell_left">QSC</td>
		        <td nowrap class="cell_field cell_right">
			        <textarea cols="<%=CON_COMMENT_COLS%>" rows="<%=CON_COMMENT_ROWS%>" name="txaQSC" maxlength="1000" class="txt_100per"/><%=apObjA_EigyouNippouNyuryokuHF.QSC %></textarea>
		        </td>
	        </tr>
	        <tr>
                <!--オペレーション-->
		        <td nowrap class="cell_header cell_left">オペレーション</td>
		        <td nowrap class="cell_field cell_right">
			        <textarea cols="<%=CON_COMMENT_COLS%>" rows="<%=CON_COMMENT_ROWS%>" name="txaOperation" maxlength="1000" class="txt_100per"/><%=apObjA_EigyouNippouNyuryokuHF.Operation %></textarea>
		        </td>
	        </tr>
	        <tr>
                <!--お客様の声-->
		        <td nowrap class="cell_header cell_left">お客様の声</td>
		        <td nowrap class="cell_field cell_right">
			        <textarea cols="<%=CON_COMMENT_COLS%>" rows="<%=CON_COMMENT_ROWS%>" name="txaOkyakusamanoKoe" maxlength="1000" class="txt_100per"/><%=apObjA_EigyouNippouNyuryokuHF.OkyakusamanoKoe %></textarea>
		        </td>
	        </tr>
	        <tr>
                <!--トレーニング-->
		        <td nowrap class="cell_header cell_left">トレーニング</td>
		        <td nowrap class="cell_field cell_right">
			        <textarea cols="<%=CON_COMMENT_COLS%>" rows="<%=CON_COMMENT_ROWS%>" name="txaTraining" maxlength="1000" class="txt_100per"/><%=apObjA_EigyouNippouNyuryokuHF.Training %></textarea>
		        </td>
	        </tr>
	        <tr>
                <!--気付いたこと-->
		        <td nowrap class="cell_header cell_left">気付いたこと</td>
		        <td nowrap class="cell_field cell_right">
			        <textarea cols="<%=CON_COMMENT_COLS%>" rows="<%=CON_COMMENT_ROWS%>" name="txaKiduitakoto" maxlength="1000" class="txt_100per"/><%=apObjA_EigyouNippouNyuryokuHF.Kiduitakoto %></textarea>
		        </td>
	        </tr>
        </table>
    </table>
	<input type="hidden" name="hidSelTenpoCd" value="<%= aplngSelTenpo %>">		<%'店舗CD%>
	<input type="hidden" name="selTenpo"      value="<%= aplngSelIndx%>">		<%'店舗Index%>
	<input type="hidden" name="hidShoriMode">	<!-- 処理モード -->
	<input type="hidden" name="hidDataExistFlg"  value="<%= apblnDataExistFlg %>"> <!--営業日報入力データ存在フラグ(True:データ有り False:データ無し)-->
		
	<%'検索ひきつぎ%>
	<input type="hidden" name="Taisyo_Year"  value="<%= Left(apstrSelUriage,4) %>">
	<input type="hidden" name="Taisyo_Month" value="<%= Mid(apstrSelUriage,6,2) %>">
	<input type="hidden" name="Taisyo_Day"   value="<%= Right(apstrSelUriage,2) %>">
	<!-- Reset用hidden項目 -->
	<input type="hidden" name="hidResetTenpoIdx" value="<%= aplngResetTenpoIdx %>">
	<input type="hidden" name="hidResetUriage"   value="<%= apstrResetUriage %>">
	<input type="hidden" name="hidResetYear"     value="<%= Left(apstrResetUriage,4) %>">
	<input type="hidden" name="hidResetMonth"    value="<%= Mid(apstrResetUriage,6,2) %>">
	<input type="hidden" name="hidResetDay"      value="<%= Right(apstrResetUriage,2) %>">
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<script type="text/javascript">
<!--

	//更新ボタンを使用可能に
	$("#imgUpdate").toggle(true);
	
	//検索部を非表示に
	asChangeKensakuDisplay("off");

	<%If apblnInputControl = True Then%>
		//TextBoxを入力不可に
        asjDisableText();
		//selectを入力不可に
		$("#divMeisai").find('select').each(function(){
            $(this).attr('disabled', true);
		});
        
        //複写日カレンダーを入力不可に
        $('#idFukushabi_Calender').removeClass('imgCalender');
        $('#idFukushabi_Calender').removeClass('point');
        $('#idFukushabi_Calender').attr('onclick','');
        $('#idFukushabi_Calender').attr('alt','');
        $('#idFukushabi_Calender').attr('src','<%=G_CON_IMG_CALENDER_DIS%>');
        
		//textareaを入力不可に
		$("#divMeisai").find('textarea').each(function(){
            $(this).attr('disabled', true);
		});
		//更新ボタンを使用不可に
		$("#imgUpdate").toggle(false);
	<%End If%>

	//複写日変更後の処理
	afAfterChangeFukushabi();

//-->
</script>

<%
End Sub

Function afTourokuMain()
'************************************************************************
'*  関数名　　　: Function afTourokuMain()
'*  機能概要　　: データ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************

	afTourokuMain = False

    '登録用変数にデータ格納
    Call asSetData()

    'トランザクション開始
	objConn.BeginTrans

    'A_営業日報入力HF登録処理
    If Not afMergeA_EigyouNippouNyuryokuHF Then
		objConn.RollbackTrans
		Exit Function
    End If

    'A_営業日報入力MF登録処理
    If Not afDeleteInsertA_EigyouNippouNyuryokuMF Then
		objConn.RollbackTrans
		Exit Function
    End If

    '未来日の使用量、金額を更新
    If Not afUpdateA_EigyouNippouNyuryokuHF Then
		objConn.RollbackTrans
		Exit Function
    End If

    'コミット
    objConn.CommitTrans

    If Request("hidDataExistFlg") Then
		apintErrCd = 11'更新
    Else
		apintErrCd = 10'登録
    End If

	afTourokuMain = True

End Function

Sub asSetData()
'************************************************************************
'*  関数名　　　: asSetData
'*  機能概要　　: 登録用変数にデータ格納
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    Dim xUpdateDateTime
    Dim xIdx
    Dim xIdxMF_Fear
    Dim xIdxMF

    xUpdateDateTime = cfSetdatetime()

    'A_営業日報入力HFオブジェクト生成
    Set apObjA_EigyouNippouNyuryokuHF = New A_EigyouNippouNyuryokuHF

    'A_営業日報入力HF
    With apObjA_EigyouNippouNyuryokuHF
        .KigyouCD			= aplngKigyoCd                       '企業CD
        .TenpoCD			= aplngSelTenpo                      '店舗CD
        .Uriagebi			= apstrSelUriage                     '売上日
        .KinyushaCD		    = Request.Form("selKinyushamei")     '記入者CD
        .Kinyushamei		= Request.Form("hidKinyushamei")     '記入者名
        .HaikiKingaku		= Request.Form("txtHaikiKingaku")    '廃棄金額
        .KeikakuTRjikan	    = Request.Form("txtKeikakuTRjikan")  '計画TR時間
        .TRjikan			= Request.Form("txtTRjikan")         'TR時間
        .DenkiMeter		    = Request.Form("txtDenkiMeter")      '電気メーター
        .DenkiSiyouryou	    = Request.Form("hidDenkiSiyouryou")  '電気使用量
        .DenkiTanka		    = Request.Form("txtDenkiTanka")      '電気単価
        .DenkiKingaku		= Request.Form("hidDenkiKingaku")    '電気金額
        .GasMeter			= Request.Form("txtGasMeter")        'ガスメーター
        .GasSiyouryou		= Request.Form("hidGasSiyouryou")    'ガス使用量
        .GasTanka			= Request.Form("txtGasTanka")        'ガス単価
        .GasKingaku		    = Request.Form("hidGasKingaku")      'ガス金額
        .SuidouMeter		= Request.Form("txtSuidouMeter")     '水道メーター
        .SuidouSiyouryou	= Request.Form("hidSuidouSiyouryou") '水道使用量
        .SuidouTanka		= Request.Form("txtSuidouTanka")     '水道単価
        .SuidouKingaku		= Request.Form("hidSuidouKingaku")   '水道金額
        .TokushGyouji		= Request.Form("txtTokushuGyouji")   '特殊行事
        .QSC				= Request.Form("txaQSC")             'QSC
        .Operation			= Request.Form("txaOperation")       'オペレーション
        .OkyakusamanoKoe	= Request.Form("txaOkyakusamanoKoe") 'お客様の声
        .Training			= Request.Form("txaTraining")        'トレーニング
        .Kiduitakoto		= Request.Form("txaKiduitakoto")     '気付いたこと
        .UserID			    = Session("LogonID")                 'ﾕｰｻﾞID
        .KousinHiduke		= xUpdateDateTime                    '更新日付
    End With

    xIdxMF_Fear = 0
    xIdxMF = 0
    apExistMeisaiFearFlg = False
    apExistMeisaiFlg = False
	For xIdx = 0 To P_CON_MEISAI_ROWS - 1
        'フェアー商品
        '出数が空の場合は、オブジェクトを作らない
        If Len(Request.Form("txtFearShutuSu" & xIdx)) Then
            apExistMeisaiFearFlg = True
            'A_営業日報入力MFオブジェクト生成
	        Redim Preserve apObjA_EigyouNippouNyuryokuMF_Fear(xIdxMF_Fear)
            Set apObjA_EigyouNippouNyuryokuMF_Fear(xIdxMF_Fear) = New A_EigyouNippouNyuryokuMF

            'A_営業日報入力MF(フェアー商品)
            With apObjA_EigyouNippouNyuryokuMF_Fear(xIdxMF_Fear)
                .KigyouCD		= aplngKigyoCd                                '企業CD
                .TenpoCD		= aplngSelTenpo                               '店舗CD
                .Uriagebi		= apstrSelUriage                              '売上日
                .ShouhinKubun	= P_CON_SHOHIN_KUBUN_FEAR                     '商品区分
                .GyouBangou		= xIdxMF_Fear + 1                             '行番号
                .Shouhinmei		= Request.Form("txtFearShouhinMei" & xIdx)    '商品名
                .ZeinukiBaika	= Request.Form("txtFearBaika" & xIdx)         '税抜売価
                .Shussu			= Request.Form("txtFearShutuSu" & xIdx)       '出数
                .UriageKingaku	= Request.Form("hidFearUriageKingaku" & xIdx) '売上金額
                .Genka			= Request.Form("txtFearGenka" & xIdx)         '原価
                .UserID			= Session("LogonID")                          'ﾕｰｻﾞID
                .KousinHiduke	= xUpdateDateTime                             '更新日付
            End With
            xIdxMF_Fear = xIdxMF_Fear + 1
        End If

        '通常商品
        '出数が空の場合は、オブジェクトを作らない
        If Len(Request.Form("txtShutuSu" & xIdx)) Then
            apExistMeisaiFlg = True
	        Redim Preserve apObjA_EigyouNippouNyuryokuMF(xIdxMF)
            Set apObjA_EigyouNippouNyuryokuMF(xIdxMF) = New A_EigyouNippouNyuryokuMF

            'A_営業日報入力MF(通常商品)
            With apObjA_EigyouNippouNyuryokuMF(xIdxMF)
                .KigyouCD		= aplngKigyoCd                            '企業CD
                .TenpoCD		= aplngSelTenpo                           '店舗CD
                .Uriagebi		= apstrSelUriage                          '売上日
                .ShouhinKubun	= P_CON_SHOHIN_KUBUN_TUUJOU               '商品区分
                .GyouBangou		= xIdxMF + 1                              '行番号
                .Shouhinmei		= Request.Form("txtShouhinMei" & xIdx)    '商品名
                .ZeinukiBaika	= Request.Form("txtBaika" & xIdx)         '税抜売価
                .Shussu			= Request.Form("txtShutuSu" & xIdx)       '出数
                .UriageKingaku	= Request.Form("hidUriageKingaku" & xIdx) '売上金額
                .Genka			= Request.Form("txtGenka" & xIdx)         '原価
                .UserID			= Session("LogonID")                      'ﾕｰｻﾞID
                .KousinHiduke	= xUpdateDateTime                         '更新日付
            End With
            xIdxMF = xIdxMF + 1
        End If
	Next
End Sub

Function afReplaceNullStringForNumeric(vValue)
    If Len(vValue) Then
        afReplaceNullStringForNumeric = 0
    Else
        afReplaceNullStringForNumeric = vValue
    End If
End Function

Function afMergeA_EigyouNippouNyuryokuHF()
'************************************************************************
'*  関数名　　　: afMergeA_EigyouNippouNyuryokuHF
'*  機能概要　　: A_営業日報入力HF 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 2003/03/25現在デモ環境のSQLSERVERが2003R2の為、MERGEが使えない。
'*              : デモ環境のSQLSERVERが2008R2に移行後はMERGE使用可
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    Dim xSql

    On Error Resume Next

 '   xSql = ""
'    xSql = xSql & "MERGE INTO A_営業日報入力HF AS HF  "
'    xSql = xSql & "    USING(VALUES "
'    xSql = xSql & "		(  "
'    xSql = xSql & "              " & apObjA_EigyouNippouNyuryokuHF.KigyouCD & " "          '企業CD
'    xSql = xSql & "            , " & apObjA_EigyouNippouNyuryokuHF.TenpoCD & " "           '店舗CD
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.Uriagebi & "' "        '売上日
'    xSql = xSql & "            , " & apObjA_EigyouNippouNyuryokuHF.KinyushaCD & " "        '記入者CD
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.Kinyushamei & "' "     '記入者名
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.HaikiKingaku) & " "      '廃棄金額
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.KeikakuTRjikan) & " "    '計画TR時間
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.TRjikan) & " "           'TR時間
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiMeter) & " "        '電気メーター
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiSiyouryou) & " "    '電気使用量
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiTanka) & " "        '電気単価
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiKingaku) & " "      '電気金額
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasMeter) & " "          'ガスメーター
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasSiyouryou) & " "      'ガス使用量
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasTanka) & " "          'ガス単価
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasKingaku) & " "        'ガス金額
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouMeter) & " "       '水道メーター
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouSiyouryou) & " "   '水道使用量
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouTanka) & " "       '水道単価
'    xSql = xSql & "            , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouKingaku) & " "     '水道金額
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.TokushGyouji & "' "    '特殊行事
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.QSC & "' "             'QSC
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.Operation & "' "       'オペレーション
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.OkyakusamanoKoe & "' " 'お客様の声
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.Training & "' "        'トレーニング
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.Kiduitakoto & "' "     '気付いたこと
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.UserID & "' "          'ﾕｰｻﾞID
'    xSql = xSql & "            , '" & apObjA_EigyouNippouNyuryokuHF.KousinHiduke & "' "    '更新日付
'    xSql = xSql & "        ) "
'    xSql = xSql & "    ) AS SOURCE(  "
'    xSql = xSql & "        企業CD "
'    xSql = xSql & "        , 店舗CD "
'    xSql = xSql & "        , 売上日 "
'    xSql = xSql & "        , 記入者CD "
'    xSql = xSql & "        , 記入者名 "
'    xSql = xSql & "        , 廃棄金額 "
'    xSql = xSql & "        , 計画TR時間 "
'    xSql = xSql & "        , TR時間 "
'    xSql = xSql & "        , 電気メーター "
'    xSql = xSql & "        , 電気使用量 "
'    xSql = xSql & "        , 電気単価 "
'    xSql = xSql & "        , 電気金額 "
'    xSql = xSql & "        , ガスメーター "
'    xSql = xSql & "        , ガス使用量 "
'    xSql = xSql & "        , ガス単価 "
'    xSql = xSql & "        , ガス金額 "
'    xSql = xSql & "        , 水道メーター "
'    xSql = xSql & "        , 水道使用量 "
'    xSql = xSql & "        , 水道単価 "
'    xSql = xSql & "        , 水道金額 "
'    xSql = xSql & "        , 特殊行事 "
'    xSql = xSql & "        , QSC "
'    xSql = xSql & "        , オペレーション "
'    xSql = xSql & "        , お客様の声 "
'    xSql = xSql & "        , トレーニング "
'    xSql = xSql & "        , 気付いたこと "
'    xSql = xSql & "        , ﾕｰｻﾞID "
'    xSql = xSql & "        , 更新日付 "
'    xSql = xSql & "    )  "
'    xSql = xSql & "        ON HF.企業CD  = SOURCE.企業CD  "
'    xSql = xSql & "        AND HF.店舗CD = SOURCE.店舗CD  "
'    xSql = xSql & "        AND HF.売上日 = SOURCE.売上日  "
'    xSql = xSql & "WHEN MATCHED THEN "
'    xSql = xSql & "UPDATE SET "
'    xSql = xSql & "    HF.記入者CD         = SOURCE.記入者CD "
'    xSql = xSql & "    , HF.記入者名       = SOURCE.記入者名 "
'    xSql = xSql & "    , HF.廃棄金額       = SOURCE.廃棄金額 "
'    xSql = xSql & "    , HF.計画TR時間     = SOURCE.計画TR時間 "
'    xSql = xSql & "    , HF.TR時間         = SOURCE.TR時間 "
'    xSql = xSql & "    , HF.電気メーター   = SOURCE.電気メーター "
'    xSql = xSql & "    , HF.電気使用量     = SOURCE.電気使用量 "
'    xSql = xSql & "    , HF.電気単価       = SOURCE.電気単価 "
'    xSql = xSql & "    , HF.電気金額       = SOURCE.電気金額 "
'    xSql = xSql & "    , HF.ガスメーター   = SOURCE.ガスメーター "
'    xSql = xSql & "    , HF.ガス使用量     = SOURCE.ガス使用量 "
'    xSql = xSql & "    , HF.ガス単価       = SOURCE.ガス単価 "
'    xSql = xSql & "    , HF.ガス金額       = SOURCE.ガス金額 "
'    xSql = xSql & "    , HF.水道メーター   = SOURCE.水道メーター "
'    xSql = xSql & "    , HF.水道使用量     = SOURCE.水道使用量 "
'    xSql = xSql & "    , HF.水道単価       = SOURCE.水道単価 "
'    xSql = xSql & "    , HF.水道金額       = SOURCE.水道金額 "
'    xSql = xSql & "    , HF.特殊行事       = SOURCE.特殊行事 "
'    xSql = xSql & "    , HF.QSC            = SOURCE.QSC "
'    xSql = xSql & "    , HF.オペレーション = SOURCE.オペレーション "
'    xSql = xSql & "    , HF.お客様の声     = SOURCE.お客様の声 "
'    xSql = xSql & "    , HF.トレーニング   = SOURCE.トレーニング "
'    xSql = xSql & "    , HF.気付いたこと   = SOURCE.気付いたこと "
'    xSql = xSql & "    , HF.ﾕｰｻﾞID         = SOURCE.ﾕｰｻﾞID "
'    xSql = xSql & "    , HF.更新日付       = SOURCE.更新日付 "
'    xSql = xSql & "WHEN NOT MATCHED THEN  "
'    xSql = xSql & "INSERT VALUES (  "
'    xSql = xSql & "    企業CD "
'    xSql = xSql & "    , 店舗CD "
'    xSql = xSql & "    , 売上日 "
'    xSql = xSql & "    , 記入者CD "
'    xSql = xSql & "    , 記入者名 "
'    xSql = xSql & "    , 廃棄金額 "
'    xSql = xSql & "    , 計画TR時間 "
'    xSql = xSql & "    , TR時間 "
'    xSql = xSql & "    , 電気メーター "
'    xSql = xSql & "    , 電気使用量 "
'    xSql = xSql & "    , 電気単価 "
'    xSql = xSql & "    , 電気金額 "
'    xSql = xSql & "    , ガスメーター "
'    xSql = xSql & "    , ガス使用量 "
'    xSql = xSql & "    , ガス単価 "
'    xSql = xSql & "    , ガス金額 "
'    xSql = xSql & "    , 水道メーター "
'    xSql = xSql & "    , 水道使用量 "
'    xSql = xSql & "    , 水道単価 "
'    xSql = xSql & "    , 水道金額 "
'    xSql = xSql & "    , 特殊行事 "
'    xSql = xSql & "    , QSC "
'    xSql = xSql & "    , オペレーション "
'    xSql = xSql & "    , お客様の声 "
'    xSql = xSql & "    , トレーニング "
'    xSql = xSql & "    , 気付いたこと "
'    xSql = xSql & "    , ﾕｰｻﾞID "
'    xSql = xSql & "    , 更新日付 "
'    xSql = xSql & "); "



    If Request("hidDataExistFlg") Then
        xSql = ""
        xSql = xSql & "UPDATE A_営業日報入力HF  "
        xSql = xSql & "SET "
        xSql = xSql & "      記入者CD = " & apObjA_EigyouNippouNyuryokuHF.KinyushaCD & " "        '記入者CD
        xSql = xSql & "    , 記入者名 = '" & apObjA_EigyouNippouNyuryokuHF.Kinyushamei & "' "     '記入者名
        xSql = xSql & "    , 廃棄金額 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.HaikiKingaku) & " "      '廃棄金額
        xSql = xSql & "    , 計画TR時間 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.KeikakuTRjikan) & " "    '計画TR時間
        xSql = xSql & "    , TR時間 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.TRjikan) & " "           'TR時間
        xSql = xSql & "    , 電気メーター = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiMeter) & " "        '電気メーター
        xSql = xSql & "    , 電気使用量 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiSiyouryou) & " "    '電気使用量
        xSql = xSql & "    , 電気単価 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiTanka) & " "        '電気単価
        xSql = xSql & "    , 電気金額 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiKingaku) & " "      '電気金額
        xSql = xSql & "    , ガスメーター = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasMeter) & " "          'ガスメーター
        xSql = xSql & "    , ガス使用量 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasSiyouryou) & " "      'ガス使用量
        xSql = xSql & "    , ガス単価 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasTanka) & " "          'ガス単価
        xSql = xSql & "    , ガス金額 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasKingaku) & " "        'ガス金額
        xSql = xSql & "    , 水道メーター = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouMeter) & " "       '水道メーター
        xSql = xSql & "    , 水道使用量 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouSiyouryou) & " "   '水道使用量
        xSql = xSql & "    , 水道単価 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouTanka) & " "       '水道単価
        xSql = xSql & "    , 水道金額 = " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouKingaku) & " "     '水道金額
        xSql = xSql & "    , 特殊行事 = '" & apObjA_EigyouNippouNyuryokuHF.TokushGyouji & "' "    '特殊行事
        xSql = xSql & "    , QSC = '" & apObjA_EigyouNippouNyuryokuHF.QSC & "' "             'QSC
        xSql = xSql & "    , オペレーション = '" & apObjA_EigyouNippouNyuryokuHF.Operation & "' "       'オペレーション
        xSql = xSql & "    , お客様の声 = '" & apObjA_EigyouNippouNyuryokuHF.OkyakusamanoKoe & "' " 'お客様の声
        xSql = xSql & "    , トレーニング = '" & apObjA_EigyouNippouNyuryokuHF.Training & "' "        'トレーニング
        xSql = xSql & "    , 気付いたこと = '" & apObjA_EigyouNippouNyuryokuHF.Kiduitakoto & "' "     '気付いたこと
        xSql = xSql & "    , ﾕｰｻﾞID = '" & apObjA_EigyouNippouNyuryokuHF.UserID & "' "          'ﾕｰｻﾞID
        xSql = xSql & "    , 更新日付 = '" & apObjA_EigyouNippouNyuryokuHF.KousinHiduke & "' "    '更新日付
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = " & apObjA_EigyouNippouNyuryokuHF.KigyouCD
        xSql = xSql & "    AND 店舗CD = " & apObjA_EigyouNippouNyuryokuHF.TenpoCD
        xSql = xSql & "    AND 売上日 = '" & apObjA_EigyouNippouNyuryokuHF.Uriagebi & "' "		
    Else
        xSql = ""
        xSql = xSql & "INSERT INTO A_営業日報入力HF (  "
        xSql = xSql & "    企業CD "
        xSql = xSql & "    , 店舗CD "
        xSql = xSql & "    , 売上日 "
        xSql = xSql & "    , 記入者CD "
        xSql = xSql & "    , 記入者名 "
        xSql = xSql & "    , 廃棄金額 "
        xSql = xSql & "    , 計画TR時間 "
        xSql = xSql & "    , TR時間 "
        xSql = xSql & "    , 電気メーター "
        xSql = xSql & "    , 電気使用量 "
        xSql = xSql & "    , 電気単価 "
        xSql = xSql & "    , 電気金額 "
        xSql = xSql & "    , ガスメーター "
        xSql = xSql & "    , ガス使用量 "
        xSql = xSql & "    , ガス単価 "
        xSql = xSql & "    , ガス金額 "
        xSql = xSql & "    , 水道メーター "
        xSql = xSql & "    , 水道使用量 "
        xSql = xSql & "    , 水道単価 "
        xSql = xSql & "    , 水道金額 "
        xSql = xSql & "    , 特殊行事 "
        xSql = xSql & "    , QSC "
        xSql = xSql & "    , オペレーション "
        xSql = xSql & "    , お客様の声 "
        xSql = xSql & "    , トレーニング "
        xSql = xSql & "    , 気付いたこと "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "    " & apObjA_EigyouNippouNyuryokuHF.KigyouCD & " "          '企業CD
        xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuHF.TenpoCD & " "           '店舗CD
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.Uriagebi & "' "        '売上日
        xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuHF.KinyushaCD & " "        '記入者CD
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.Kinyushamei & "' "     '記入者名
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.HaikiKingaku) & " "      '廃棄金額
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.KeikakuTRjikan) & " "    '計画TR時間
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.TRjikan) & " "           'TR時間
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiMeter) & " "        '電気メーター
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiSiyouryou) & " "    '電気使用量
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiTanka) & " "        '電気単価
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiKingaku) & " "      '電気金額
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasMeter) & " "          'ガスメーター
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasSiyouryou) & " "      'ガス使用量
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasTanka) & " "          'ガス単価
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasKingaku) & " "        'ガス金額
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouMeter) & " "       '水道メーター
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouSiyouryou) & " "   '水道使用量
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouTanka) & " "       '水道単価
        xSql = xSql & "    , " & afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouKingaku) & " "     '水道金額
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.TokushGyouji & "' "    '特殊行事
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.QSC & "' "             'QSC
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.Operation & "' "       'オペレーション
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.OkyakusamanoKoe & "' " 'お客様の声
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.Training & "' "        'トレーニング
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.Kiduitakoto & "' "     '気付いたこと
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.UserID & "' "          'ﾕｰｻﾞID
        xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuHF.KousinHiduke & "' "    '更新日付
        xSql = xSql & ")  "
    End If
	
	objConn.execute xSql
	If err<>0 Then
	'エラー時
        Call asOutputLogTxt("afMergeA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If
	
	afMergeA_EigyouNippouNyuryokuHF = True

End Function

Function afDeleteInsertA_EigyouNippouNyuryokuMF()
'************************************************************************
'*  関数名　　　: afDeleteInsertA_EigyouNippouNyuryokuMF
'*  機能概要　　: A_営業日報入力MF 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xIdx

    On Error Resume Next

    xSql = ""
    xSql = xSql & "DELETE FROM A_営業日報入力MF "
    xSql = xSql & "WHERE "
    xSql = xSql & "    A_営業日報入力MF.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND A_営業日報入力MF.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND A_営業日報入力MF.売上日 = '" & apstrSelUriage & "' "
	
	objConn.execute xSql
	If err<>0 Then
	'エラー時
        Call asOutputLogTxt("afDeleteInsertA_EigyouNippouNyuryokuMF", "meisai.asp", xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If

    'フェアー商品
    If apExistMeisaiFearFlg Then
        For xIdx = 0 To Ubound(apObjA_EigyouNippouNyuryokuMF_Fear)
            xSql = ""
            xSql = xSql & "INSERT INTO A_営業日報入力MF (  "
            xSql = xSql & "    企業CD "
            xSql = xSql & "    , 店舗CD "
            xSql = xSql & "    , 売上日 "
            xSql = xSql & "    , 商品区分 "
            xSql = xSql & "    , 行番号 "
            xSql = xSql & "    , 商品名 "
            xSql = xSql & "    , 税抜売価 "
            xSql = xSql & "    , 出数 "
            xSql = xSql & "    , 売上金額 "
            xSql = xSql & "    , 原価 "
            xSql = xSql & "    , ﾕｰｻﾞID "
            xSql = xSql & "    , 更新日付 "
            xSql = xSql & ")  "
            xSql = xSql & "VALUES (  "
            xSql = xSql & "    " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).KigyouCD
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).TenpoCD
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Uriagebi & "' "
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).ShouhinKubun
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).GyouBangou
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Shouhinmei & "' "
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).ZeinukiBaika
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Shussu
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).UriageKingaku
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Genka
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).UserID & "' "
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).KousinHiduke & "' "
            xSql = xSql & ")  "

	        objConn.execute xSql
	        If err<>0 Then
	        'エラー時
                Call asOutputLogTxt("afDeleteInsertA_EigyouNippouNyuryokuMF", "meisai.asp", xSql,"")
		        apintErrCd = P_CON_ERR_DATABASE_ERROR
		        Exit Function
	        End If
        Next
    End If

    '通常商品
    If apExistMeisaiFlg Then
        For xIdx = 0 To Ubound(apObjA_EigyouNippouNyuryokuMF)
            xSql = ""
            xSql = xSql & "INSERT INTO A_営業日報入力MF (  "
            xSql = xSql & "    企業CD "
            xSql = xSql & "    , 店舗CD "
            xSql = xSql & "    , 売上日 "
            xSql = xSql & "    , 商品区分 "
            xSql = xSql & "    , 行番号 "
            xSql = xSql & "    , 商品名 "
            xSql = xSql & "    , 税抜売価 "
            xSql = xSql & "    , 出数 "
            xSql = xSql & "    , 売上金額 "
            xSql = xSql & "    , 原価 "
            xSql = xSql & "    , ﾕｰｻﾞID "
            xSql = xSql & "    , 更新日付 "
            xSql = xSql & ")  "
            xSql = xSql & "VALUES (  "
            xSql = xSql & "    " & apObjA_EigyouNippouNyuryokuMF(xIdx).KigyouCD
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).TenpoCD
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF(xIdx).Uriagebi & "' "
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).ShouhinKubun
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).GyouBangou
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF(xIdx).Shouhinmei & "' "
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).ZeinukiBaika
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).Shussu
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).UriageKingaku
            xSql = xSql & "    , " & apObjA_EigyouNippouNyuryokuMF(xIdx).Genka
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF(xIdx).UserID & "' "
            xSql = xSql & "    , '" & apObjA_EigyouNippouNyuryokuMF(xIdx).KousinHiduke & "' "
            xSql = xSql & ")  "

	        objConn.execute xSql
	        If err<>0 Then
	        'エラー時
                Call asOutputLogTxt("afDeleteInsertA_EigyouNippouNyuryokuMF", "meisai.asp", xSql,"")
		        apintErrCd = P_CON_ERR_DATABASE_ERROR
		        Exit Function
	        End If
        Next
    End If

	afDeleteInsertA_EigyouNippouNyuryokuMF = True

End Function

Function afUpdateA_EigyouNippouNyuryokuHF()
'************************************************************************
'*  関数名　　　: afUpdateA_EigyouNippouNyuryokuHF
'*  機能概要　　: 未来日の使用量、金額を更新
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xData
    Dim xDenkiMeter
    Dim xGasMeter
    Dim xSuidouMeter

    On Error Resume Next

    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "      HF.売上日 "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_営業日報入力HF AS HF "
    xSql = xSql & "WHERE "
    xSql = xSql & "    HF.企業CD = " & aplngKigyoCd
    xSql = xSql & "    AND HF.店舗CD = " & aplngSelTenpo
    xSql = xSql & "    AND HF.売上日 > '" & apstrSelUriage & "' "
    xSql = xSql & "    AND (HF.電気メーター IS NOT NULL OR HF.ガスメーター IS NOT NULL OR HF.水道メーター IS NOT NULL)"
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    HF.売上日 "

	Select Case cfGetSearchData(xSql, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afUpdateA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
            afUpdateA_EigyouNippouNyuryokuHF = True
			Exit Function
		Case SQL_SUCCESS
            xDenkiMeter  = afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.DenkiMeter)
            xGasMeter    = afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.GasMeter)
            xSuidouMeter = afReplaceNullStringToNULL(apObjA_EigyouNippouNyuryokuHF.SuidouMeter)
            xSql = ""
            xSql = xSql & "UPDATE A_営業日報入力HF  "
            xSql = xSql & "SET "

            If Len(apObjA_EigyouNippouNyuryokuHF.DenkiMeter) Then
                xSql = xSql & "    電気使用量 = CASE  "
                xSql = xSql & "        WHEN (電気メーター - " & xDenkiMeter & ") < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.電気メーター最大値 - 電気メーター - " & xDenkiMeter
                xSql = xSql & "        ELSE 電気メーター - " & xDenkiMeter & "  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 電気金額 = CASE  "
                xSql = xSql & "        WHEN (電気メーター - " & xDenkiMeter & ") < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.電気メーター最大値 - 電気メーター - " & xDenkiMeter & ") * 電気単価  "
                xSql = xSql & "        ELSE (電気メーター - " & xDenkiMeter & ") * 電気単価  "
                xSql = xSql & "        END "
                xSql = xSql & "    , ガス使用量 = CASE  "
                xSql = xSql & "        WHEN (ガスメーター - " & xGasMeter & ") < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.ガスメーター最大値 - ガスメーター - " & xGasMeter & "  "
                xSql = xSql & "        ELSE ガスメーター - " & xGasMeter & "  "
                xSql = xSql & "        END "
                xSql = xSql & "    , ガス金額 = CASE  "
                xSql = xSql & "        WHEN (ガスメーター - " & xGasMeter & ") < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.ガスメーター最大値 - ガスメーター - " & xGasMeter & ") * ガス単価  "
                xSql = xSql & "        ELSE (ガスメーター - " & xGasMeter & ") * ガス単価  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 水道使用量 = CASE  "
                xSql = xSql & "        WHEN (水道メーター - " & xSuidouMeter & ") < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.水道メーター最大値 - 水道メーター - " & xSuidouMeter & "  "
                xSql = xSql & "        ELSE 水道メーター - " & xSuidouMeter & "  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 水道金額 = CASE  "
                xSql = xSql & "        WHEN (水道メーター - " & xSuidouMeter & ") < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.水道メーター最大値 - 水道メーター - " & xSuidouMeter & ") * 水道単価  "
                xSql = xSql & "        ELSE (水道メーター - " & xSuidouMeter & ") * 水道単価  "
                xSql = xSql & "        END  "
            Else
                xSql = xSql & "    電気使用量 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.電気メーター - PREV.電気メーター) < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.電気メーター最大値 - A_営業日報入力HF.電気メーター - PREV.電気メーター  "
                xSql = xSql & "        ELSE A_営業日報入力HF.電気メーター - PREV.電気メーター  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 電気金額 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.電気メーター - PREV.電気メーター) < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.電気メーター最大値 - A_営業日報入力HF.電気メーター - PREV.電気メーター) * A_営業日報入力HF.電気単価  "
                xSql = xSql & "        ELSE (A_営業日報入力HF.電気メーター - PREV.電気メーター) * A_営業日報入力HF.電気単価  "
                xSql = xSql & "        END "
                xSql = xSql & "    , ガス使用量 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.ガスメーター - PREV.ガスメーター) < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.ガスメーター最大値 - A_営業日報入力HF.ガスメーター - PREV.ガスメーター  "
                xSql = xSql & "        ELSE A_営業日報入力HF.ガスメーター - PREV.ガスメーター  "
                xSql = xSql & "        END "
                xSql = xSql & "    , ガス金額 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.ガスメーター - PREV.ガスメーター) < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.ガスメーター最大値 - A_営業日報入力HF.ガスメーター - PREV.ガスメーター) * A_営業日報入力HF.ガス単価  "
                xSql = xSql & "        ELSE (A_営業日報入力HF.ガスメーター - PREV.ガスメーター) * A_営業日報入力HF.ガス単価  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 水道使用量 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.水道メーター - PREV.水道メーター) < 0  "
                xSql = xSql & "        THEN MNT_光熱費管理.水道メーター最大値 - A_営業日報入力HF.水道メーター - PREV.水道メーター  "
                xSql = xSql & "        ELSE A_営業日報入力HF.水道メーター - PREV.水道メーター  "
                xSql = xSql & "        END "
                xSql = xSql & "    , 水道金額 = CASE  "
                xSql = xSql & "        WHEN (A_営業日報入力HF.水道メーター - PREV.水道メーター) < 0  "
                xSql = xSql & "        THEN (MNT_光熱費管理.水道メーター最大値 - A_営業日報入力HF.水道メーター - PREV.水道メーター) * A_営業日報入力HF.水道単価  "
                xSql = xSql & "        ELSE (A_営業日報入力HF.水道メーター - PREV.水道メーター) * A_営業日報入力HF.水道単価  "
                xSql = xSql & "        END  "
            End If
            xSql = xSql & "FROM "
            xSql = xSql & "    A_営業日報入力HF  "
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT TOP 1  "
            xSql = xSql & "              MNT.企業CD "
            xSql = xSql & "            , MNT.店舗CD "
            xSql = xSql & "            , MNT.電気メーター最大値 "
            xSql = xSql & "            , MNT.ガスメーター最大値 "
            xSql = xSql & "            , MNT.水道メーター最大値  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            MNT_光熱費管理 AS MNT  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            MNT.企業CD = " & aplngKigyoCd
            xSql = xSql & "            AND MNT.店舗CD IN (0, " & aplngSelTenpo & ")  "
            xSql = xSql & "        ORDER BY "
            xSql = xSql & "            MNT.店舗CD DESC "
            xSql = xSql & "    ) MNT_光熱費管理  "
            xSql = xSql & "        ON MNT_光熱費管理.企業CD = A_営業日報入力HF.企業CD  "
            xSql = xSql & "        AND MNT_光熱費管理.店舗CD = A_営業日報入力HF.店舗CD  "

            If Len(apObjA_EigyouNippouNyuryokuHF.DenkiMeter) = 0 Then
                xSql = xSql & "    LEFT JOIN (  "
                xSql = xSql & "        SELECT TOP 1 "
                xSql = xSql & "              企業CD "
                xSql = xSql & "            , 店舗CD "
                xSql = xSql & "            , '" & xData & "' AS 売上日 "
                xSql = xSql & "            , 売上日 AS 並び替え用売上日 "
                xSql = xSql & "            , 電気メーター "
                xSql = xSql & "            , 電気単価 "
                xSql = xSql & "            , ガスメーター "
                xSql = xSql & "            , ガス単価 "
                xSql = xSql & "            , 水道メーター  "
                xSql = xSql & "            , 水道単価  "
                xSql = xSql & "        FROM "
                xSql = xSql & "            A_営業日報入力HF  "
                xSql = xSql & "        WHERE "
                xSql = xSql & "            企業CD = " & aplngKigyoCd
                xSql = xSql & "            AND 店舗CD = " & aplngSelTenpo
                xSql = xSql & "            AND 売上日 < '" & apstrSelUriage & "'"
                xSql = xSql & "            AND (電気メーター > 0 OR ガスメーター > 0 OR 水道メーター > 0) "
                xSql = xSql & "        ORDER BY "
                xSql = xSql & "            並び替え用売上日 DESC "
                xSql = xSql & "    ) AS PREV  "
                xSql = xSql & "        ON PREV.企業CD = A_営業日報入力HF.企業CD  "
                xSql = xSql & "        AND PREV.店舗CD = A_営業日報入力HF.店舗CD  "
                xSql = xSql & "        AND PREV.売上日 = A_営業日報入力HF.売上日  "
            End If

            xSql = xSql & "WHERE "
            xSql = xSql & "    A_営業日報入力HF.企業CD = " & aplngKigyoCd
            xSql = xSql & "    AND A_営業日報入力HF.店舗CD = " & aplngSelTenpo
            xSql = xSql & "    AND A_営業日報入力HF.売上日 = '" & xData & "' "

	        objConn.execute xSql
	        If err<>0 Then
	        'エラー時
                Call asOutputLogTxt("afUpdateA_EigyouNippouNyuryokuHF", "meisai.asp", xSql,"")
		        apintErrCd = P_CON_ERR_DATABASE_ERROR
		        Exit Function
	        End If
	End Select

	afUpdateA_EigyouNippouNyuryokuHF = True

End Function

Function afReplaceNullStringToNULL(vValue)
'************************************************************************
'*  関数名　　　: afReplaceNullStringToNULL
'*  機能概要　　: 引数が空文字の場合、"NULL"を返す
'*  引数　　　　: vValue
'*  戻り値　　　: vValue / "NULL"
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
    If Len(vValue) Then
        afReplaceNullStringToNULL = vValue
    Else
        afReplaceNullStringToNULL = "NULL"
    End If
End Function
%>
