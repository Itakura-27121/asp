<!-- Rev24.3.18 meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : meisai_vbs.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.23）
'*  更新履歴    : Rev 20.7.23  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 24.3.18  V2A9-1038 (保守対応)仕入割戻条件が表示されない商品について） by 鈴木
'************************************************************************

	'■変数宣言
	'ワーク検索結果情報の保持配列
	Dim apWork_RecordCnt
	Dim apWork_RecordTbl()	
	'明細件数
	Dim apMeisai_MeisaiCount
	'明細項目表示用情報の保持配列
	Dim apMeisai_KomokuCnt
	Dim apMeisai_KomokuTbl()
	'明細表示用情報の保持配列
	Dim apMeisai_InfoCnt
	Dim apMeisai_InfoTbl()
	'仕入割戻情報の保持配列
	Dim apMeisai_SiireWarimodosiCnt
	Dim apMeisai_SiireWarimodosiTbl()
	Dim apMeisai_SiireWarimodosiData()
		
	
	'■定数宣言
	'出力項目のインデックス
	Const P_CON_KOMOKU_NO           = 0		'項目番号
	Const P_CON_KOMOKU_NAME         = 1		'項目出力名称
	Const P_CON_KOMOKU_EXPLAIN		= 2		'項目説明
	Const P_CON_ALWAYS_OUTPUT       = 3		'常時表示フラグ
	Const P_CON_POP_TENKAI          = 4		'POP展開有無
	Const P_CON_POP_TENKAI_COUNT    = 5		'POP展開数
	Const P_CON_POP_TENKAI_NAME		= 6		'POP展開名称
	Const P_CON_OUTPUT_NO			= 7		'出力順
	'その他
	Const P_CON_IMG_INDEX			= 0		'画像ファイルのIndex値
	Const P_CON_KAIKEIZOKUSEI		= 5		'会計属性の項目ｶﾃｺﾞﾘ番号
	
	'出力値のインデックス(デフォルト画面用)
	Const P_CON_KKCODE                      = 0		'KK商品コード
	Const P_CON_SYOHIN_NAME                 = 1		'商品名（漢字）
	Const P_CON_IRISU                       = 2		'入数
	Const P_CON_JANCODE                     = 3		'JANコード
	Const P_CON_GTIN                        = 4		'GTIN
	Const P_CON_SDPCODE                     = 5		'SDPコード
	Const P_CON_MAKER_PVCODE                = 6		'メーカーPVコード
	Const P_CON_SYOHIN_BUMON                = 7		'商品部門
	Const P_CON_CATEGORY                    = 8		'カテゴリー
	Const P_CON_TOKEI_BUMON                 = 9		'統計部門
	Const P_CON_TOKEICODE                   = 10	'統計コード
	Const P_CON_YOSANGROUPCODE              = 11	'予算グループコード
	Const P_CON_YOSANKANRI                  = 12	'予算管理
	Const P_CON_YOSANCODE                   = 13	'予算コード
	Const P_CON_MAKERCODE                   = 14	'メーカーコード
	Const P_CON_NISUGATA                    = 15	'荷姿
	Const P_CON_YOKI_KEITAI                 = 16	'容器形態
	Const P_CON_YORYO                       = 17	'容量
	Const P_CON_BARA_WEIGHT                 = 18	'バラ重量
	Const P_CON_KOKEI_WEIGHT                = 19	'固形重量
	Const P_CON_SENDO_KANRI                 = 20	'鮮度管理
	Const P_CON_GENSANKOKU                  = 21	'原産国
	Const P_CON_HOKAN                       = 22	'保管
	Const P_CON_PBSIGN                      = 23	'PBサイン
	Const P_CON_FUTEIKAN                    = 24	'不定貫
	Const P_CON_CASESIZE_LENGTH             = 25	'ケースサイズ_縦
	Const P_CON_CASESIZE_WIDTH              = 26	'ケースサイズ_横
	Const P_CON_CASESIZE_HEIGHT             = 27	'ケースサイズ_高さ
	Const P_CON_BARASIZE_LENGTH             = 28	'バラサイズ_縦
	Const P_CON_BARASIZE_WIDTH              = 29	'バラサイズ_横
	Const P_CON_BARASIZE_HEIGHT             = 30	'バラサイズ_高さ
	Const P_CON_BALLSIZE_LENGTH             = 31	'ボールサイズ_縦
	Const P_CON_BALLSIZE_WIDTH              = 32	'ボールサイズ_横
	Const P_CON_BALLSIZE_HEIGHT             = 33	'ボールサイズ_高さ
	Const P_CON_KAIKEI_TANI                 = 34	'会計単位
	Const P_CON_KAIKEI_TANI_SYOHINBUMON     = 35	'会計単位別商品部門
	Const P_CON_KAKAKU_KAITEIBI             = 36	'適用開始日
	Const P_CON_NEW_SHIIRESAKICODE          = 37	'新仕入先コード
	Const P_CON_NEW_SYOHIZEI_KBN            = 38	'新 消費税区分
	Const P_CON_NEW_SHIIRETANKA_BARA        = 39	'新仕入単価バラ
	Const P_CON_NEW_KAIINTENTANKA_BARA      = 40	'新会員店単価バラ
	Const P_CON_NEW_OOROSITANKA_BARA        = 41	'新大卸単価バラ
	Const P_CON_NEW_OROSITANKA_BARA         = 42	'新卸単価バラ
	Const P_CON_NEW_TANKA5_BARA             = 43	'新単価５バラ
	Const P_CON_NEW_TANKA6_BARA             = 44	'新単価６バラ
	Const P_CON_NEW_KOURITANKA_BARA         = 45	'新小売単価バラ
	Const P_CON_NEW_SHIIRETANKA_CASE        = 46	'新仕入単価ケース
	Const P_CON_NEW_KAIINTENTANKA_CASE      = 47	'新会員店単価ケース
	Const P_CON_NEW_OOROSITANKA_CASE        = 48	'新大卸単価ケース
	Const P_CON_NEW_OROSITANKA_CASE         = 49	'新卸単価ケース
	Const P_CON_NEW_TANKA5_CASE             = 50	'新単価５ケース
	Const P_CON_NEW_TANKA6_CASE             = 51	'新単価６ケース
	Const P_CON_NEW_KOURITANKA_CASE         = 52	'新小売単価ケース
	Const P_CON_OLD_SHIIRESAKICODE          = 53	'旧仕入先コード
	Const P_CON_OLD_SYOHIZEI_KBN            = 54	'旧 消費税区分
	Const P_CON_OLD_SHIIRETANKA_BARA        = 55	'旧仕入単価バラ
	Const P_CON_OLD_KAIINTENTANKA_BARA      = 56	'旧会員店単価バラ
	Const P_CON_OLD_OOROSITANKA_BARA        = 57	'旧大卸単価バラ
	Const P_CON_OLD_OROSITANKA_BARA         = 58	'旧卸単価バラ
	Const P_CON_OLD_TANKA5_BARA             = 59	'旧単価５バラ
	Const P_CON_OLD_TANKA6_BARA             = 60	'旧単価６バラ
	Const P_CON_OLD_KOURITANKA_BARA         = 61	'旧小売単価バラ
	Const P_CON_OLD_SHIIRETANKA_CASE        = 62	'旧仕入単価ケース
	Const P_CON_OLD_KAIINTENTANKA_CASE      = 63	'旧会員店単価ケース
	Const P_CON_OLD_OOROSITANKA_CASE        = 64	'旧大卸単価ケース
	Const P_CON_OLD_OROSITANKA_CASE         = 65	'旧卸単価ケース
	Const P_CON_OLD_TANKA5_CASE             = 66	'旧単価５ケース
	Const P_CON_OLD_TANKA6_CASE             = 67	'旧単価６ケース
	Const P_CON_OLD_KOURITANKA_CASE         = 68	'旧小売単価ケース
	'Const P_CON_ALLERGY_KOMUGI              = 69	'アレルギー物質：小麦
	'Const P_CON_ALLERGY_SOBA                = 70	'アレルギー物質：そば
	'Const P_CON_ALLERGY_EGG                 = 71	'アレルギー物質：卵
	'Const P_CON_ALLERGY_MILK                = 72	'アレルギー物質：乳
	'Const P_CON_ALLERGY_PEANUT              = 73	'アレルギー物質：落花生
	'Const P_CON_ALLERGY_EBI                 = 74	'アレルギー物質：えび
	'Const P_CON_ALLERGY_KANI                = 75	'アレルギー物質：かに
	'Const P_CON_ALLERGY_AWABI               = 76	'アレルギー物質：あわび
	'Const P_CON_ALLERGY_IKA                 = 77	'アレルギー物質：いか
	'Const P_CON_ALLERGY_IKURA               = 78	'アレルギー物質：いくら
	'Const P_CON_ALLERGY_ORANGE              = 79	'アレルギー物質：オレンジ
	'Const P_CON_ALLERGY_KIWI                = 80	'アレルギー物質：キウイフルーツ
	'Const P_CON_ALLERGY_BEEF                = 81	'アレルギー物質：牛肉
	'Const P_CON_ALLERGY_KURUMI              = 82	'アレルギー物質：くるみ
	'Const P_CON_ALLERGY_SALMON              = 83	'アレルギー物質：さけ
	'Const P_CON_ALLERGY_SABA                = 84	'アレルギー物質：さば
	'Const P_CON_ALLERGY_DAIZU               = 85	'アレルギー物質：大豆
	'Const P_CON_ALLERGY_CHICKEN             = 86	'アレルギー物質：鶏肉
	'Const P_CON_ALLERGY_PORK                = 87	'アレルギー物質：豚肉
	'Const P_CON_ALLERGY_MATUTAKE            = 88	'アレルギー物質：まつたけ
	'Const P_CON_ALLERGY_PEACH               = 89	'アレルギー物質：もも
	'Const P_CON_ALLERGY_YAMAIMO             = 90	'アレルギー物質：やまいも
	'Const P_CON_ALLERGY_APPLE               = 91	'アレルギー物質：りんご
	'Const P_CON_ALLERGY_GELATIN             = 92	'アレルギー物質：ゼラチン
	'Const P_CON_ALLERGY_BANANA              = 93	'アレルギー物質：バナナ
	'Const P_CON_ALLERGY_KEISAN_TANI         = 94	'計算単位
	'Const P_CON_ALLERGY_ENERGY              = 95	'エネルギー(kcal)
	'Const P_CON_ALLERGY_TANPAKUSHITU        = 96	'たんぱく質(g)
	'Const P_CON_ALLERGY_SHISHITU            = 97	'脂質(g)
	'Const P_CON_ALLERGY_TANSUIKABUTU        = 98	'炭水化物(g)
	'Const P_CON_ALLERGY_NATORIUMU           = 99	'ナトリウム(mg)
	'Const P_CON_IDENSHI_KBN                 = 100	'遺伝子組み換え区分
	'Const P_CON_IDENSHI_HYOJI               = 101	'遺伝子組み換え表示の有無
	'Const P_CON_IDENSHI_GIMU                = 102	'遺伝子組み換え義務表示
	Const P_CON_SYUBETU_DOSU                = 103	'種別度数
	Const P_CON_JIISYURUI                   = 104	'JII酒類分類
	Const P_CON_AJI                         = 105	'味
	Const P_CON_TYPE1                       = 106	'タイプⅠ
	Const P_CON_TYPE2                       = 107	'タイプⅡ
	Const P_CON_EKISUBUN                    = 108	'エキス分
	Const P_CON_ALCOHOL_DOSU                = 109	'アルコール度数
	Const P_CON_SANDO                       = 110	'酸度
	Const P_CON_NIHONSYUDO                  = 111	'日本酒度
	Const P_CON_YOKI_KAISYU                 = 112	'容器回収
	Const P_CON_HAKODAI                     = 113	'箱代
	Const P_CON_BINTARUDAI                  = 114	'瓶樽代
	Const P_CON_GAZOU_INDEX                 = 115	'画像
	Const P_CON_JICODE                      = 116	'JIコード
	Const P_CON_CASESIZE_WEIGHT             = 117	'ケースサイズ重量
	Const P_CON_BARASIZE_WEIGHT             = 118	'バラサイズ重量
	Const P_CON_BALLSIZE_WEIGHT             = 119	'ボールサイズ重量
	Const P_CON_KK_SHOHIZEI_KBN             = 120	'KK消費税区分
	Const P_CON_SHOUHIZEI_RATE              = 121	'消費税率

%>

<%
Function afInitialize_Meisai()
'************************************************************************
'*  関数名　　: Function afInitialize_Meisai() 
'*  機能概要　: 明細画面の初期処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.10.11 新規作成 by 土井
'             : Rev13.09.18 デフォルト画面、管理仕入価格対応 by 内田
'             : Rev18.7.23  仕入割戻マスタが存在しない場合の表示不具合対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIndex
	Dim xIndex2
	Dim xstrJICode
	Dim xDBConnect
		
	afInitialize_Meisai = False
	'--------------------------------------------------
	' 明細件数を取得
	'--------------------------------------------------
	If agstrJICode = "0" Then
		xSql = ""
		xSql = xSql & " SELECT JIコード"
		xSql = xSql & " FROM WM_DFS検索結果"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
		xSql = xSql & "   AND 選択ﾌﾗｸﾞ = 1"	
		xSql = xSql & "   AND 表示順 <> 0"	
		xSql = xSql & "   AND JIコード <> ''"	
		'SQL実行
		Select Case cfMkArraySearchDataSecond(xSql, apWork_RecordCnt, apWork_RecordTbl, False)
			Case SQL_NG
				agintDefault_ErrCd = 99
				Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Exit Function
			Case SQL_DATA_NONE
				'0件の場合、処理をぬける
				agintDefault_ErrCd = 10
				Call csOutputLogTxt(0, "afInitialize_Meisai(meisai_vbs.asp):対象データ無し【SQL】" & xSql, "Debug", SESSION("PROCID"))	
				Exit Function			
		End Select
		'ストアド引数をセット
		xstrJICode = ""
	Else
		'引数の値をセット
		apWork_RecordCnt = 1
		xstrJICode = agstrJICode
	End If


	'--------------------------------------------------
	' 明細表示用項目情報を取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT MNT_DFS出力項目詳細.項目番号"
	xSql = xSql & ", MNT_DFS出力項目詳細.項目出力名称"
	xSql = xSql & ", MNT_DFS出力項目詳細.項目説明"
	xSql = xSql & ", MNT_DFS出力項目詳細.常時表示ﾌﾗｸﾞ"
	xSql = xSql & ", MNT_DFS出力項目詳細.POP展開"
	xSql = xSql & ", MNT_DFS出力項目詳細.POP展開ﾍﾟｱ項番"
	xSql = xSql & ", MNT_DFS出力項目詳細.POP展開名称"
	xSql = xSql & ", IsNull(M_DFS出力項目制御.出力順, 0) 出力順"
	xSql = xSql & "  FROM MNT_DFS出力項目詳細"
	xSql = xSql & "  LEFT JOIN M_DFS出力項目制御 "
	xSql = xSql & "	   ON MNT_DFS出力項目詳細.ﾊﾟﾀｰﾝID = M_DFS出力項目制御.ﾊﾟﾀｰﾝID"
    xSql = xSql & "   AND MNT_DFS出力項目詳細.項目ｶﾃｺﾞﾘ = M_DFS出力項目制御.項目ｶﾃｺﾞﾘ"
	xSql = xSql & "   AND MNT_DFS出力項目詳細.項目番号 = M_DFS出力項目制御.項目番号"
	xSql = xSql & " WHERE MNT_DFS出力項目詳細.ﾊﾟﾀｰﾝID = " & agintPatternID
	xSql = xSql & "   AND (MNT_DFS出力項目詳細.項目ｶﾃｺﾞﾘ = " & agintKomokuCategory
    'デフォルト画面の場合は常時表示項目は表示しない
	If CInt(Trim(CStr(apCommand_CategoryTbl(P_SPECIAL_LAYOUT, agintKomokuCategoryIndex)))) = 1 Then
    	xSql = xSql & "		)"
    Else
    	xSql = xSql & "		OR MNT_DFS出力項目詳細.常時表示ﾌﾗｸﾞ = 1)"
    End If
	xSql = xSql & " ORDER BY MNT_DFS出力項目詳細.常時表示ﾌﾗｸﾞ DESC"
	xSql = xSql & "	, M_DFS出力項目制御.出力順"
	xSql = xSql & "	, MNT_DFS出力項目詳細.項目番号"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apMeisai_KomokuCnt, apMeisai_KomokuTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 20
			Exit Function
	End Select
	

	'--------------------------------------------------
	' 明細表示用情報を取得（ストアドの呼び出し）
	'--------------------------------------------------
	'スペックリスト作成呼び出し
	If CStr(Request("hidInitFlg")) <> "1" Then
		xSql = ""
		xSql = xSql & " EXECUTE PWUM_K商品SPスペックリスト作成"
		xSql = xSql & " '" & agstrSessionID & "'"		'セッションID
		xSql = xSql & ", '" & agstrDefault_WorkDateTime & "'"	'作成日時
		xSql = xSql & ", " & CLng(Session("Wk_ComCd"))	'仕入先コード
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		End If
	End If

	xSql = ""
	xSql = xSql & " EXECUTE " & apCommand_CategoryTbl(P_PROCEDURE, agintKomokuCategoryIndex)
	xSql = xSql & " '" & agstrBaseDate & "'"		'基準日
	xSql = xSql & ", " & CLng(Session("Wk_ComCd"))	'仕入先コード
	xSql = xSql & ", '" & agstrGroupCd & "'"		'グループコード
	xSql = xSql & ", '" & xstrJICode & "'"			'JIコード
	xSql = xSql & ", '" & agstrSessionID & "'"		'セッションID
	xSql = xSql & ", '" & agstrDefault_WorkDateTime & "'"	'作成日時
	xSql = xSql & ", '" & agstrKaikeiUnit & "'"		'会計単位
	'ストアド実行
	Select Case cfMkArraySearchDataSecond(xSql, apMeisai_InfoCnt, apMeisai_InfoTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_DATA_NONE
			Call csOutputLogTxt(0, "afInitialize_Meisai(meisai_vbs.asp):対象データ無し【SQL】" & xSql, "Debug", SESSION("PROCID"))	
			agintDefault_ErrCd = 10
			Exit Function
	End Select	
	
	'明細件数をセット
	apMeisai_MeisaiCount = apMeisai_InfoCnt
		
	'--------------------------------------------------
	' 会計属性または特殊ﾚｲｱｳﾄﾌﾗｸﾞが1(デフォルト画面)の場合
	' 仕入割戻しデータ取得
	'--------------------------------------------------
	apMeisai_SiireWarimodosiCnt = 1
	If agintKomokuCategory = P_CON_KAIKEIZOKUSEI or CInt(Trim(CStr(apCommand_CategoryTbl(P_SPECIAL_LAYOUT, agintKomokuCategoryIndex)))) = 1 Then
		xSql = ""
		xSql = xSql & "SELECT WM_DFS検索結果.JIコード"
		xSql = xSql & "     , (SELECT 名称 FROM MNT_DFSマスタコードリスト WHERE システム識別='K' AND 識別CD=5 AND 項目番号=5 AND コード = UM_K仕入割戻マスタ.リベート対象チャネル)"
		xSql = xSql & "     , UM_K仕入割戻マスタ.[リベート基準値（％）]"
		xSql = xSql & "     , UM_K仕入割戻マスタ.[リベート基準値（バラ）]"
		xSql = xSql & "  FROM (SELECT *"
		xSql = xSql & "          FROM WM_DFS検索結果"
		xSql = xSql & "         WHERE WM_DFS検索結果.SESSIONID = '" & agstrSessionID & "'" 
		xSql = xSql & "           AND WM_DFS検索結果.作成日時 = '" & agstrDefault_WorkDateTime & "'" 
		xSql = xSql & "           AND WM_DFS検索結果.JIコード  <> ''"
		xSql = xSql & "           AND WM_DFS検索結果.表示順 <> 0 "
		If xstrJICode = "" Then
			xSql = xSql & "           AND WM_DFS検索結果.選択ﾌﾗｸﾞ = 1"
		Else
			xSql = xSql & "           AND WM_DFS検索結果.JIコード = '" & xstrJICode & "'"
		End If
		xSql = xSql & "       ) WM_DFS検索結果"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       UM_K商品マスタ基本属性部"
		xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = " & CLng(Session("Wk_ComCd"))
		xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
		xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       UM_K仕入割戻マスタ"
		xSql = xSql & "    ON UM_K仕入割戻マスタ.会計単位 = '" & agstrKaikeiUnit & "'"
		xSql = xSql & "   AND UM_K仕入割戻マスタ.商品コード = UM_K商品マスタ基本属性部.国分商品コード"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WM_DFS検索結果.表示順"
		xSql = xSql & "     , WM_DFS検索結果.JIコード"
		xSql = xSql & "     , UM_K仕入割戻マスタ.リベート対象チャネル"

		Select Case cfMkArraySearchDataSecond(xSql, apMeisai_SiireWarimodosiCnt, apMeisai_SiireWarimodosiTbl, False)
			Case SQL_NG
				agintDefault_ErrCd = 99
				Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				Dim xTmp1
				Dim xTmp2
				Dim xTmp3
				Dim xTmp4
				Dim xVal
				Dim xUnit
				Dim xJICode
				Dim xCnt
				Dim xCnt2
				Redim apMeisai_SiireWarimodosiData(3,apMeisai_MeisaiCount-1)
				xJICode = apMeisai_SiireWarimodosiTbl(0, 0)
				xCnt = 0
				xCnt2 = 0
				'明細件数分処理
				For xIndex = 0 to apMeisai_MeisaiCount - 1
					'仕入割戻し件数分処理
					xTmp1 = ""
					xTmp2 = ""
					xTmp3 = ""
    				xTmp4 = ""
					If (apMeisai_SiireWarimodosiCnt = 0) Or (xCnt2 <> 0 And xCnt2 >= (apMeisai_SiireWarimodosiCnt -1)) Then
					Else
					For xIndex2 = xCnt to apMeisai_SiireWarimodosiCnt - 1
						'JIコードが変わったら次Index処理へ
						If xJICode <> apMeisai_SiireWarimodosiTbl(0, xIndex2) Then
							xJICode = apMeisai_SiireWarimodosiTbl(0, xIndex2)
							xCnt = xIndex2
							exit for
						Else
							xCnt2 = xIndex2
						End If

                        If CInt(Trim(CStr(apCommand_CategoryTbl(P_SPECIAL_LAYOUT, agintKomokuCategoryIndex)))) = 1 Then
                            'デフォルト画面
                            If apMeisai_InfoTbl(P_CON_KAKAKU_KAITEIBI,xIndex) <= agstrBaseDate then
                                '適用開始日≧基準日
                                '仕入単価 = 新仕入単価バラ
                                xUnit = apMeisai_InfoTbl(P_CON_NEW_SHIIRETANKA_BARA,xIndex)
                            Else
                                '適用開始日≦基準日
                                '仕入単価 = 旧仕入単価バラ
                                xUnit = apMeisai_InfoTbl(P_CON_OLD_SHIIRETANKA_BARA,xIndex)
                            End If
                        Else
                            '会計単位属性
                            If apMeisai_InfoTbl(11,xIndex) <= agstrBaseDate then
                                '適用開始日≧基準日
                                '仕入単価 = 新仕入単価バラ
                                xUnit = apMeisai_InfoTbl(19,xIndex)
                            Else
                                '適用開始日≦基準日
                                '仕入単価 = 旧仕入単価バラ
                                xUnit = apMeisai_InfoTbl(33,xIndex)
                            End If
                        End If
                        
                        If IsNull(xUnit) Then
                            xUnit = 0
                        End If

    					'仕入割戻マスタが存在する場合のみ値をセット
                        If IsNull(apMeisai_SiireWarimodosiTbl(1, xIndex2)) = False Then
                     	   '管理仕入価格（基本） = 仕入単価 - リベート基準値（バラ） - (仕入単価*リベート基準値（％）/100)
                     	   xVal = Cdbl(xUnit) - CDbl(apMeisai_SiireWarimodosiTbl(3, xIndex2)) - (Cdbl(xUnit) * CDbl(apMeisai_SiireWarimodosiTbl(2, xIndex2)) / 100)

							If xIndex2 = xCnt Then
								xTmp1 = apMeisai_SiireWarimodosiTbl(1, xIndex2)
								xTmp2 = apMeisai_SiireWarimodosiTbl(2, xIndex2)
								xTmp3 = apMeisai_SiireWarimodosiTbl(3, xIndex2)
                     	        xTmp4 = xVal '管理仕入価格（基本）の値
							Else
								xTmp1 = xTmp1 & "$" & apMeisai_SiireWarimodosiTbl(1, xIndex2)
								xTmp2 = xTmp2 & "$" & apMeisai_SiireWarimodosiTbl(2, xIndex2)
								xTmp3 = xTmp3 & "$" & apMeisai_SiireWarimodosiTbl(3, xIndex2)						
								xTmp4 = xTmp4 & "$" & xVal '管理仕入価格（基本）の値
							End If
                        End If

					Next
					End If
					'$区切りのデータを配列に格納
					apMeisai_SiireWarimodosiData(0,xIndex) = xTmp1
					apMeisai_SiireWarimodosiData(1,xIndex) = xTmp2
					apMeisai_SiireWarimodosiData(2,xIndex) = xTmp3
					apMeisai_SiireWarimodosiData(3,xIndex) = xTmp4
				Next				
		End Select
	Else
		Redim apMeisai_SiireWarimodosiData(3,apMeisai_MeisaiCount-1)
		For xIndex = 0 to apMeisai_MeisaiCount - 1
			apMeisai_SiireWarimodosiData(0,xIndex) = ""
			apMeisai_SiireWarimodosiData(1,xIndex) = ""
			apMeisai_SiireWarimodosiData(2,xIndex) = ""
			apMeisai_SiireWarimodosiData(3,xIndex) = ""
		Next	
	End If


	'正常終了
	afInitialize_Meisai = True
	
End Function
%>


<%
Function afKomoku_Reference(xIndex)
'************************************************************************
'*  関数名　　: Function afKomoku_Reference() 
'*  機能概要　: デフォルト画面の項目説明有無
'*  引数　　　: 無し
'*  戻り値　　: セル出力内容
'*  備考　　　:
'*  更新履歴　: Rev13.09.18 新規作成 by 内田
'************************************************************************
	Dim xKomokuReferenceFlg
	Dim xKomokuVal
	
	select case xIndex
	case 91     '五大栄養素
	    xKomokuVal = left(apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex),2) & "<br />" & right(apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex),3)
	case 98     '遺伝子組み換え
	    xKomokuVal = left(apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex),3) & "<br />" & right(apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex),4)
	case else
	    xKomokuVal = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex)
	end select
		
	If apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex) <> "" Then	
		'項目説明有り
		xKomokuReferenceFlg = 1
	Else
	    '項目説明有り
		xKomokuReferenceFlg = 0
	End If

    If xKomokuReferenceFlg = 1 Then
        'HTMLに出力する内容を生成
    	select case xIndex
    	case 58, 59, 60, 61
            afKomoku_Reference = "<a class=""cell_font02"" href=""javascript:void(0)"" onClick=""afOpenPopupItemLayer();afDisplayMessage_ItemLayer('" & apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) & "','" & apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex) & "');""><font class=""cell_font02"">" & xKomokuVal & "</font></a>"
        case else
            afKomoku_Reference = "<a class=""cell_font01"" href=""javascript:void(0)"" onClick=""afOpenPopupItemLayer();afDisplayMessage_ItemLayer('" & apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) & "','" & apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex) & "');""><font class=""cell_font01"">" & xKomokuVal & "</font></a>"
        end select
    Else
        afKomoku_Reference = xKomokuVal
    End If


End Function
%>