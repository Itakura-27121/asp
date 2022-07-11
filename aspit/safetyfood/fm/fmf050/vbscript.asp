<%
'************************************************************************
'*  ファイル名	: vbscript.asp
'*  機能概要	: 商品データ照会での使用関数をモジュール化
'*  備考		:★★★　注意！！ ★★★
'*      		:このファイルはfmf050以外からも使用されています。(fmf030、fmf100、gmfd60 など)
'*      		:改修の際は他プログラムへの影響範囲をチェックしましょう！
'*  更新履歴	: 2009/11/09 Ver 001 新規作成 by 鈴木
'*				: 2010/08/16 Ver 002 情報公開可能年月日を加味しないよう修正  by 土井
'*				: 2010/10/18 Ver 003 検索条件SQL作成を外部関数化を追加 by 鈴木
'*				: 2010/10/21 Ver 004 抽出速度改善 by 鈴木
'*				: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'*              : Rev 14.9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'*              : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*              : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
	
	'■ 定数宣言
	'ログイン別処理モード
	Const P_CON_MODE_SHIIRE = 2	'仕入先ログイン
	Const P_CON_MODE_KIGYO  = 3	'企業/FDBログイン
	Const P_CON_MODE_MAKER  = 6	'メーカーログイン
	
	'検索条件区分(あいまい検索入力に入力された複数項目の検索方法)
	Const P_CON_SEARCH_KUBUN_AND  = "0"	'AND
	Const P_CON_SEARCH_KUBUN_OR   = "1"	'OR
	Const P_CON_SEARCH_KUBUN_NONE = "2"	'含まない
	'検索条件作成時の置換文字列
	Const P_CON_SEARCH_REPLACE = "___REPLACE___"
	
	'Rev 14.7.10 Add Start
	Const P_CON_SEARCH_KUBUN_ALL   = "0"	'全商品情報
	Const P_CON_SEARCH_KUBUN_MINE  = "1"	'自社食材マスタ登録分

	Const P_CON_SEARCH_KUBUN_ATAI  = "0"	'値指定
	Const P_CON_SEARCH_KUBUN_HANI  = "1"	'範囲指定

	Const P_CON_SEARCH_KUBUN_BASIC   = "0"	'基本パターン
	Const P_CON_SEARCH_KUBUN_JISYA   = "1"	'自社登録パターン
	Const P_CON_SEARCH_KUBUN_PUBLIC  = "2"	'共通パターン
	'Rev 14.7.10 Add End
	
%>


<%
Function afFDBdataSearch2(vstrKigyoCd, vstrTenpoCd, vstrSysDate, vintTransFlg)
'************************************************************************
'*  関数名		: afFDBdataSearch2()
'*  版数		: 002
'*  機能概要	: 検索データを取得し、ワークテーブルに登録
'*  引数		: vstrKigyoCd : 企業CD
'*				: vstrTenpoCd : 店舗CD
'*				: vstrSysDate : ワーク作成システム日付
'*				: vintTransFlg : 遷移フラグ ("":ﾃﾞｰﾀ照会 "0":関連付けﾏｽﾀ(仕入先) "2":関連付けﾏｽﾀ(企業)
'*  戻り値		: True:処理成功 False:処理失敗
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/10/21 Ver 002 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 by 鈴木
'*				: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'************************************************************************
	Dim xflgResult
	Dim xSqlSubQuery_G
	Dim xSqlSubQuery_K
	Dim xSqlSubQuery_Syokuzai
	Dim xintMode
    Dim xstrAllDataFlg
	Dim xstrOnlySelf1Flg
	Dim xstrOnlySelf2Flg
	Dim xstrOnlySelf3Flg

On Error Resume Next

	afFDBdataSearch2 = False
	
	'Rev 14.7,10 add
	If Request("rdoSansyou") = P_CON_SEARCH_KUBUN_ALL OR _
	   Request("rdoSansyou") = "" Then
		xstrAllDataFlg = P_CON_SEARCH_KUBUN_ALL
	Else
		xstrAllDataFlg=""
	End If

	'----------------------------------------------
	' ログイン別処理モードの設定
	'----------------------------------------------
	If Trim(CStr(Session("wk_ComType"))) = CON_SIIRE Then
		xintMode = P_CON_MODE_SHIIRE
	ElseIf (Trim(CStr(Session("wk_ComType"))) = CON_HONBU) _
			 Or (Trim(CStr(Session("wk_ComType"))) = CON_TENPO) _
			 Or (Trim(CStr(Request("hidKbn"))) = "1") Then
		xintMode = P_CON_MODE_KIGYO
		If Request("chkOnlySelfVal1") = "1" Then xstrOnlySelf1Flg = "1" Else xstrOnlySelf1Flg = "0"
		If Request("chkOnlySelfVal2") = "1" Then xstrOnlySelf2Flg = "1" Else xstrOnlySelf2Flg = "0"
		If Request("chkOnlySelfVal3") = "1" Then xstrOnlySelf3Flg = "1" Else xstrOnlySelf3Flg = "0"
		If Request("chkOnlySelfVal1") <> "1" AND _
			Request("chkOnlySelfVal2") <> "1" AND _
			Request("chkOnlySelfVal3") <> "1" Then
			xstrOnlySelf1Flg = "1"
			xstrOnlySelf2Flg = "1"
			xstrOnlySelf3Flg = "1"
		End If
	Else
		xintMode = P_CON_MODE_MAKER
	End If
	
	'----------------------------------------------
	'　ワークデータ削除
	'----------------------------------------------
	If Not afDeleteWkData(vstrSysDate) Then
		Call csOutputLogTxt(err.number, "aaaa:" & err.Description, "Error","fmf051")
		Exit Function
	End If
	
	'----------------------------------------------
	'　検索対象データの元になるサブクエリSQLを取得
	'----------------------------------------------
	xSqlSubQuery_Syokuzai = ""
	Select Case xintMode
		Case P_CON_MODE_SHIIRE
			xSqlSubQuery_G = afGetSubQuery_Shiire(vstrKigyoCd, vintTransFlg)
			xSqlSubQuery_K = ""
		Case P_CON_MODE_KIGYO
			'Rev 14.7.10 edit 参照対象に応じた処理
			If  xstrAllDataFlg = P_CON_SEARCH_KUBUN_ALL Then	'**参照対象：全商品情報
				'商品情報登録元_仕入先 or ﾒｰｶｰ にﾁｪｯｸ有りの場合
				If xstrOnlySelf2Flg = "1" OR xstrOnlySelf3Flg = "1"  Then
					xSqlSubQuery_G = afGetSubQuery_Kigyo_Public(vstrKigyoCd, vstrTenpoCd)
				End If
				'商品情報登録元_企業 にﾁｪｯｸ有りの場合
				If xstrOnlySelf1Flg = "1"Then
					xSqlSubQuery_K = afGetSubQuery_Kigyo_SelfRegist(vstrKigyoCd, vstrTenpoCd, vintTransFlg)
				End If
			Else												'**参照対象：食材情報
				'食材マスタ主体の場合、商品情報と食材の関連付いているデータを先に抽出
				Select Case Trim(CStr(Request("rdoShohinExist")))
					Case "0"	'*関連付け"有"の場合
						'商品情報登録元_仕入先 or ﾒｰｶｰ にﾁｪｯｸ有りの場合
						If xstrOnlySelf2Flg = "1" OR xstrOnlySelf3Flg = "1"  Then
							xSqlSubQuery_G = afGetSubQuery_Kigyo_Public(vstrKigyoCd, vstrTenpoCd)
						End If
						'商品情報登録元_企業 にﾁｪｯｸ有りの場合
						If xstrOnlySelf1Flg = "1"Then
							xSqlSubQuery_K = afGetSubQuery_Kigyo_SelfRegist(vstrKigyoCd, vstrTenpoCd, vintTransFlg)
						End If

					Case "1"	'*関連付け"無"の場合
						xSqlSubQuery_G = ""
						xSqlSubQuery_K = ""
						xSqlSubQuery_Syokuzai = "1"

					Case "2"	'*関連付け"全て"の場合
						'商品情報登録元_仕入先 or ﾒｰｶｰ にﾁｪｯｸ有りの場合						
						If xstrOnlySelf2Flg = "1" OR xstrOnlySelf3Flg = "1"  Then
							xSqlSubQuery_G = afGetSubQuery_Kigyo_Public(vstrKigyoCd, vstrTenpoCd)
						End If
						'商品情報登録元_企業 にﾁｪｯｸ有りの場合
						If xstrOnlySelf1Flg = "1"Then
							xSqlSubQuery_K = afGetSubQuery_Kigyo_SelfRegist(vstrKigyoCd, vstrTenpoCd, vintTransFlg)
						End If
						xSqlSubQuery_Syokuzai = "1"

				End Select

			End If

		Case P_CON_MODE_MAKER
			xSqlSubQuery_G = afGetSubQuery_Maker(vstrKigyoCd)
			xSqlSubQuery_K = ""
	End Select

	'Rev 14.7.10 edit
	'If (xSqlSubQuery_G = "") And (xSqlSubQuery_K = "") Then
	If (xSqlSubQuery_G = "") And (xSqlSubQuery_K = "") And (xSqlSubQuery_Syokuzai = "") Then
		'エラー
		Exit Function
	End If
	
	'----------------------------------------------
	' ワークテーブルにデータを登録する
	'----------------------------------------------
	If (xSqlSubQuery_G <> "") Or (xSqlSubQuery_K <> "") Then
		If Not afInsertSearchWkData(xintMode, vstrKigyoCd, vstrSysDate, xSqlSubQuery_G, xSqlSubQuery_K) Then
			'エラー
			Exit Function
		End If
	End If
	'Rev 14.7.10 edit 食材データを登録
	If (xSqlSubQuery_Syokuzai <> "") Then
		If Not afInsertSearchWkData_Food(xintMode, vstrKigyoCd, vstrSysDate) Then
			'エラー
			Exit Function
		End If
	End If
	
	'正常終了
	afFDBdataSearch2 = True
	
End Function
%>


<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                            ワークデータ操作
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afInsertSearchWkData(vintMode, vstrKigyoCd, vstrSysDate, vstrSubQuery_G, vstrSubQuery_K)
'************************************************************************
'*  関数名		: afInsertSearchWkData() 
'*  版数		: 004
'*  機能概要	: 検索対象ワークデータを元に、検索条件に応じて新たなワークデータを登録
'*  引数		: vintMode       : 処理モード
'*				: vstrKigyoCd    : 企業CD
'*				: vstrSysDate    : ワーク作成システム日付
'*				: vstrSubQuery_G : 検索対象商品情報を保持するサブクエリ(業者)
'*				: vstrSubQuery_K : 検索対象商品情報を保持するサブクエリ(企業)
'*  戻り値		: True:処理成功 False:処理失敗
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/07/12 Ver 002 PB/NB分類項目追加　by 神田
'*				: 2010/09/09 Ver 003 原材料に「含まない」追加対応　by 樋野
'*				: 2010/10/21 Ver 004 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 by 鈴木
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'*              : Rev 14.9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
	Dim xSql
    Dim xstrAllDataFlg
	Dim xstrOnlySelf1Flg
	Dim xstrOnlySelf2Flg
	Dim xstrOnlySelf3Flg
	
On Error Resume Next

	'Rev 14.7.10 add
	If Request("rdoSansyou") = P_CON_SEARCH_KUBUN_ALL OR _
	   Request("rdoSansyou") = "" Then
		xstrAllDataFlg = P_CON_SEARCH_KUBUN_ALL
	Else
		xstrAllDataFlg=""
	End If

	'Rev 14.7.10 add
	'----------------------------------------------
	' ログイン別処理モードの設定
	'----------------------------------------------
	If Trim(CStr(Session("wk_ComType"))) = CON_SIIRE Then
		xstrOnlySelf1Flg = "0"
		If Request("chkOnlySelfVal1") = "1" Then xstrOnlySelf2Flg = "1" Else xstrOnlySelf2Flg = "0"
		If Request("chkOnlySelfVal3") = "1" Then xstrOnlySelf3Flg = "1" Else xstrOnlySelf3Flg = "0"
		If Request("chkOnlySelfVal1") <> "1" And Request("chkOnlySelfVal3") <> "1" Then
			xstrOnlySelf2Flg = "1"
			xstrOnlySelf3Flg = "1"
		End If
	ElseIf (Trim(CStr(Session("wk_ComType"))) = CON_HONBU) _
			 Or (Trim(CStr(Session("wk_ComType"))) = CON_TENPO) _
			 Or (Trim(CStr(Request("hidKbn"))) = "1") Then
		If Request("chkOnlySelfVal1") = "1" Then xstrOnlySelf1Flg = "1" Else xstrOnlySelf1Flg = "0"
		If Request("chkOnlySelfVal2") = "1" Then xstrOnlySelf2Flg = "1" Else xstrOnlySelf2Flg = "0"
		If Request("chkOnlySelfVal3") = "1" Then xstrOnlySelf3Flg = "1" Else xstrOnlySelf3Flg = "0"
		If Request("chkOnlySelfVal1") <> "1" AND _
			Request("chkOnlySelfVal2") <> "1" AND _
			Request("chkOnlySelfVal3") <> "1" Then
			xstrOnlySelf1Flg = "1"
			xstrOnlySelf2Flg = "1"
			xstrOnlySelf3Flg = "1"
		End If
	Else
	   xstrOnlySelf1Flg = "0"
	   xstrOnlySelf2Flg = "0"
	   xstrOnlySelf3Flg = "1"
	End If
	afInsertSearchWkData = False
	
	'----------------------------------------------
	' SQLを作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = xSql & "INSERT INTO WM_FDB商品情報 ("
    xSql = xSql & "       SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 業者CD"
    xSql = xSql & "     , 業者名称"
    xSql = xSql & "     , 商品情報業者CD"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカープライベートコード"
	xSql = xSql & "     , 共通商品コード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , 商品名"
	xSql = xSql & "     , JICFS名称"
	xSql = xSql & "     , 希望小売価格"
	xSql = xSql & "     , 内容量"
	xSql = xSql & "     , 内容量単位 "
	xSql = xSql & "     , 発売日"
	xSql = xSql & "     , 最新更新日付"
	xSql = xSql & "     , FDBFLG"
	xSql = xSql & "     , 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 企業登録ﾌﾗｸﾞ"
	xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 企業公開商品ﾌﾗｸﾞ ) "
	'▼▼▼▼▼▼▼ 通常商品情報の抽出SQL ▼▼▼▼▼▼▼
	If vstrSubQuery_G <> "" Then
		'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       TOP " & (CInt(FDB_SEARCH_MAX) + 1) '←最大値以上は登録しても表示しないから意味無い
		xSql = xSql & "       '" & SESSION.SessionID & "'"
		xSql = xSql & "     , '" & vstrSysDate & "'"
		xSql = xSql & "     , WM_FDB商品情報.業者食材CD"
		xSql = xSql & "     , WM_FDB商品情報.業者食材名称"
		xSql = xSql & "     , WM_FDB商品情報.業者CD"
		xSql = xSql & "     , WM_FDB商品情報.業者名称"
		xSql = xSql & "     , WM_FDB商品情報.商品情報業者CD"
		xSql = xSql & "     , WM_FDB商品情報.メーカーコード"
		xSql = xSql & "     , WM_FDB商品情報.メーカープライベートコード"
		xSql = xSql & "     , WM_FDB商品情報.共通商品コード"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
		xSql = xSql & "     , WM_FDB商品情報.JICFS名称"
		xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
		xSql = xSql & "     , WM_FDB商品情報.内容量単位"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "     , WM_FDB商品情報.FDBFLG"
		xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙ業者CD"
		xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙﾌﾗｸﾞ"
'		xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
		Select Case vintMode 
		    Case P_CON_MODE_SHIIRE
                xSql = xSql & "     , WM_FDB商品情報.企業公開商品ﾌﾗｸﾞ"
            Case P_CON_MODE_KIGYO,P_CON_MODE_MAKER
                xSql = xSql & "     , 0 AS 企業公開商品ﾌﾗｸﾞ"
		End Select
		'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
		xSql = xSql & "  FROM (" & vstrSubQuery_G & ") WM_FDB商品情報"
		' WM_FDB商品情報 ← M_FDB商品情報_商品基本他 ← M_FDB商品情報_****
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
		xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
		xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
		xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
		xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
		xSql = xSql & afGetSqlJoinSearchFdbInfo(0)	'← FDB情報保持テーブルをJOIN
		'検索条件として用いるため、情報を保持するﾃｰﾌﾞﾙとJOIN
		Select Case vintMode
			Case P_CON_MODE_SHIIRE
				'  M_FDB商品情報_商品基本他 ← 食材関連付けサブクエリ ← M_業者企業食材
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(vintMode, vstrKigyoCd, 0, CStr(Request("selKigyo")))
				xSql = xSql & "       ) M_FDB商品関連"
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_業者企業食材"
				xSql = xSql & "    ON M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
				xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
			Case P_CON_MODE_KIGYO
				'  M_FDB商品情報_商品基本他 ← 食材関連付けサブクエリ ← M_業者企業食材 ← M_企業食材
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(vintMode, vstrKigyoCd, 0, CStr(Request("selSiire")))
				xSql = xSql & "       ) M_FDB商品関連"
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
				xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
				xSql = xSql & "  LEFT JOIN "
				xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
				xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
				xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
				xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
 				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
				xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
				xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
			Case P_CON_MODE_MAKER
		End Select
		'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
		xSql = xSql & " WHERE 1 = 1 "
		If xstrOnlySelf2Flg <> "1" AND xstrOnlySelf3Flg = "1" Then
			xSql = xSql & " AND WM_FDB商品情報.FDBFLG = 1  "
		End If
		If xstrOnlySelf2Flg = "1"  AND xstrOnlySelf3Flg <> "1" Then
			xSql = xSql & " AND WM_FDB商品情報.FDBFLG <> 1  "
		End If
		xSql = xSql & afGetSearchSql_ShohinInfo(vintMode, vstrSysDate)	'← 商品情報の検索条件
	End If
	'▲▲▲▲▲▲▲ 通常商品情報の抽出SQL ▲▲▲▲▲▲▲
	
	'通常商品情報、企業登録商品情報の両方の登録を行う場合、『UNION』句を付加
	If (vstrSubQuery_G <> "") And (vstrSubQuery_K <> "") Then
		xSql = xSql & " UNION "
	End If
	
	'▼▼▼▼▼▼▼ 企業商品情報の抽出SQL ▼▼▼▼▼▼▼
	If vstrSubQuery_K <> "" Then
		'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       TOP " & (CInt(FDB_SEARCH_MAX) + 1) '←最大値以上は登録しても表示しないから意味無い
		xSql = xSql & "       '" & SESSION.SessionID & "'"
		xSql = xSql & "     , '" & vstrSysDate & "'"
		xSql = xSql & "     , WM_FDB商品情報.業者食材CD"
		xSql = xSql & "     , WM_FDB商品情報.業者食材名称"
		xSql = xSql & "     , WM_FDB商品情報.業者CD"
		xSql = xSql & "     , WM_FDB商品情報.業者名称"
		xSql = xSql & "     , WM_FDB商品情報.商品情報業者CD"
		xSql = xSql & "     , WM_FDB商品情報.メーカーコード"
		xSql = xSql & "     , WM_FDB商品情報.メーカープライベートコード"
		xSql = xSql & "     , WM_FDB商品情報.共通商品コード"  
		xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"  
		xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
		xSql = xSql & "     , WM_FDB商品情報.JICFS名称"
		xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
		xSql = xSql & "     , WM_FDB商品情報.内容量単位"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
		xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "     , WM_FDB商品情報.FDBFLG"
		xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙ業者CD"
		xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
		xSql = xSql & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
		Select Case vintMode 
		    Case P_CON_MODE_SHIIRE
                xSql = xSql & "     , WM_FDB商品情報.企業公開商品ﾌﾗｸﾞ"
            Case P_CON_MODE_KIGYO,P_CON_MODE_MAKER
                xSql = xSql & "     , 0 AS 企業公開商品ﾌﾗｸﾞ"
		End Select
		'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
		xSql = xSql & "  FROM (" & vstrSubQuery_K & ") WM_FDB商品情報"
		'  WM_FDB商品情報 ← M_FDB商品情報_商品基本他_企業 ← M_FDB商品情報_****_企業
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
		xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.企業CD "
		xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
		xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
		xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
		xSql = xSql & afGetSqlJoinSearchFdbInfo(1)	'← FDB情報保持テーブルをJoin
		'  M_FDB商品情報_商品基本他_企業 ← 食材関連付け用サブクエリ ← M_業者企業食材 ← M_企業食材
		xSql = xSql & "  LEFT JOIN"
		Select Case vintMode 
		    Case P_CON_MODE_SHIIRE
				xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(vintMode, vstrKigyoCd, 1, CStr(Request("selKigyo")))
            Case P_CON_MODE_KIGYO,P_CON_MODE_MAKER
				xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(vintMode, vstrKigyoCd, 1, CStr(Request("selSiire")))
		End Select
		xSql = xSql & "       ) M_FDB商品関連"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品関連.変換業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD"
		xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
		xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
 		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
		xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
		xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
		'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
		xSql = xSql & " WHERE 1 = 1 "
		If xstrOnlySelf1Flg = "1" or xstrOnlySelf3Flg = "1"  Then
			xSql = xSql & "   AND (" 
			If xstrAllDataFlg = P_CON_SEARCH_KUBUN_ALL OR xstrAllDataFlg = P_CON_SEARCH_KUBUN_MINE Then
				If xstrOnlySelf1Flg = "1" Then
					xSql = xSql & "  WM_FDB商品情報.企業登録ﾌﾗｸﾞ IN(1,2,3)  "
				End If
				If xstrOnlySelf3Flg = "1" Then
					If xstrOnlySelf1Flg = "1" Then
						xSql = xSql & "  OR  "
					End If
					xSql = xSql & "  WM_FDB商品情報.FDBFLG = 1  "
	            		ELSE
					If xstrOnlySelf1Flg = "1" Then
						xSql = xSql & "  OR  "
					End If
					xSql = xSql & "  WM_FDB商品情報.FDBFLG <> 1  "
				End If
			ELSE
				If xstrOnlySelf1Flg = "1" Then
					If Request("rdoShohinExist") = "0" Then                    '商品関連有無（0：有り,1：無し,2：全て）
						xSql = xSql & "  WM_FDB商品情報.企業登録ﾌﾗｸﾞ IN(1,2)  "
					ElseIf Request("rdoShohinExist") = "1" Then
						xSql = xSql & "  WM_FDB商品情報.企業登録ﾌﾗｸﾞ IN(3)  "
					Else
						
						xSql = xSql & "  WM_FDB商品情報.企業登録ﾌﾗｸﾞ IN(1,2.3)  "
					End If
				End If
				If xstrOnlySelf3Flg = "1" Then
					If xstrOnlySelf1Flg = "1" Then
						xSql = xSql & "  OR  "
					End If
					xSql = xSql & "  WM_FDB商品情報.FDBFLG = 1  "
	            		ELSE
					If xstrOnlySelf1Flg = "1" Then
						xSql = xSql & "  OR  "
					End If
					xSql = xSql & "  WM_FDB商品情報.FDBFLG <> 1  "
				End If
			End If
			xSql = xSql & "  ) "
		End If
		xSql = xSql & afGetSearchSql_ShohinInfo(vintMode, vstrSysDate)	'← 商品情報の検索条件
	End If
	'▲▲▲▲▲▲▲ 企業商品情報の抽出SQL ▲▲▲▲▲▲▲


	'----------------------------------------------
	'　SQL実行
	'----------------------------------------------
	objConn.EXECUTE xSql
	Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Debug","fmf052")
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
		Exit Function
	End If
	
	'正常終了
	afInsertSearchWkData = True
End Function
%>

<%
Function afDeleteWkData(vstrSysDate)
'************************************************************************
'*  関数名　　: afDeleteWkData() 
'*  版数　　　: 001
'*  機能概要　: 指定作成日時のワークデータを削除する
'*  引数　　　: vstrSysDate : 作成日時
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrNewStrTime

On Error Resume Next

	afDeleteWkData = False
	
	'SQL作成
	xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vstrSysDate & "'"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afDeleteWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
		Exit Function
	End If
	
	'正常終了
	afDeleteWkData = True
End Function
%>



<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                              データ取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afGetMustItemList(vstrSysDate, ByRef vlngDataCnt, ByRef varrDataTbl())
'************************************************************************
'*  関数名　　: afGetMustItemList() 
'*  版数　　　: 001
'*  機能概要　: 検索に用いる必須項目の一覧を取得する
'*  引数　　　: vstrSysDate   : 必須項目ワークの作成日時
'*      　　　: vlngDataCnt   : 必須項目の件数(OUT)
'*      　　　: varrDataTbl() : 必須項目のリスト(OUT)
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

On Error Resume Next
	
	'戻値のクリア
	afGetMustItemList = False
	vlngDataCnt = 0
	Erase varrDataTbl
	
	If Trim(CStr(Request("chkMustItemAnother"))) = "ON" Then
		'----------------------------------------------
		'　自社以外の必須項目を利用する場合
		'----------------------------------------------
		'取引先区分、CDの設定を行う
		Dim xstrAiteCd
		Dim xintAiteKbn
		Select Case Trim(CStr(Session("wk_ComType")))
			Case "2"
				xintAiteKbn = 3
			Case "6"
				xintAiteKbn = 2
		End Select
		xstrAiteCd = Trim(CStr(Request("selKigyo")))
		If (xstrAiteCd = "") Or (xstrAiteCd = "NOSELECT") Then
			xstrAiteCd = "0"
		End If
		'ワークから必須項目一覧を取得
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
		xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
		xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定 WITH(NOLOCK)"
		xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "   (SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	    xSql = xSql & "         UNION ALL "
	    xSql = xSql & "        SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	    xSql = xSql & "         WHERE EXISTS"
	    xSql = xSql & "               (SELECT *"
	    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	    xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	    xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	    xSql = xSql & "               )"
	    xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"		
		xSql = xSql & "    ON WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.SESSIONID  = '" & Session.SessionID & "'"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.作成日時   = '" & vstrSysDate & "'"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.取引先CD   =  " & xstrAiteCd
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.取引先区分 =  " & xintAiteKbn
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.照会ﾌﾗｸﾞ   = 1"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.選択ﾌﾗｸﾞ   = 1"
		'SQL実行
		Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
			Case SQL_NG
				'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
				Exit Function
					
			Case SQL_DATA_NONE
				'データ無しの場合、ワークが未作成なので指定取引先のマスタから取得
				xSql = ""
				xSql = xSql & "SELECT DISTINCT M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
				xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
				xSql = xSql & "  FROM M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
				xSql = xSql & "  LEFT JOIN"
                xSql = xSql & "   (SELECT *"
	            xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	            xSql = xSql & "         UNION ALL "
	            xSql = xSql & "        SELECT *"
	            xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	            xSql = xSql & "         WHERE EXISTS"
	            xSql = xSql & "               (SELECT *"
	            xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	            xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	            xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	            xSql = xSql & "               )"
	            xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
				xSql = xSql & "    ON M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
				xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
				xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = " & xintAiteKbn
				If xstrAiteCd <> "0" Then
					xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD   = " & xstrAiteCd
				Else
					xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD IN ( "
					If xintAiteKbn = 3 Then
						xSql = xSql & "SELECT M_企業.企業CD"
						xSql = xSql & "  FROM M_企業選択"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       M_企業"
						xSql = xSql & "    ON M_企業選択.企業CD = M_企業.企業CD"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       M_企業修正"
						xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
						xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCd")
						xSql = xSql & "   AND M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1"
					Else
						xSql = xSql & "SELECT 関連仕入先CD"
						xSql = xSql & "  FROM M_ﾒｰｶｰ仕入先 WITH(NOLOCK)"
						xSql = xSql & " WHERE ASPITﾒｰｶｰCD = " & Session("wk_ComCd")
					End If
					xSql = xSql & "       ) "
				End If
				'SQL実行
				Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
					Case SQL_NG
						'異常終了
						apintErrCd = 99
						Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
						Exit Function
				End Select
					
			Case SQL_SUCCESS
				'成功
		End Select
		
	Else
		'----------------------------------------------
		'　自社の必須項目を利用する場合
		'----------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT DISTINCT M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
		xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
		xSql = xSql & "  FROM M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
		xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "   (SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	    xSql = xSql & "         UNION ALL "
	    xSql = xSql & "        SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	    xSql = xSql & "         WHERE EXISTS"
	    xSql = xSql & "               (SELECT *"
	    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	    xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	    xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	    xSql = xSql & "               )"
	    xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
		xSql = xSql & "    ON M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
		If Trim(CStr(Session("wk_ComType"))) <> "4" Then
			xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = " & Session("wk_ComType")
		Else
			xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = 3"
		End If
		xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD   = " & Session("wk_ComCd")
		'SQL実行
		Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
			Case SQL_NG
				'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
				Exit Function
		End Select
			
	End If
	
	'正常終了
	afGetMustItemList = True
End Function
%>

<%
Function afGetWkDataCnt(vstrSysDate, ByRef vlngDataCnt)
'************************************************************************
'*  関数名　　: afGetWkDataCnt() 
'*  版数　　　: 001
'*  機能概要　: ワークデータの件数を取得する
'*  引数　　　: vstrSysDate : 作成日時
'*      　　　: vlngDataCnt : データ件数(OUT)
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

On Error Resume Next

	afGetWkDataCnt = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT COUNT(*)"
	xSql = xSql & "  FROM WM_FDB商品情報"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & vstrSysDate & "'"
	'SQL実行	
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp, False)
		Case SQL_NG
			Exit Function
		Case SQL_SUCCESS
			vlngDataCnt = CLng(xarrTemp(0,0))
	End Select
	
	'正常終了
	afGetWkDataCnt = True
End Function
%>

<%
Function afIsFinet_Shiire(vstrSiireCd, ByRef vblnFinetFlg)
'************************************************************************
'*  関数名　　: afIsFinet_Shiire() 
'*  版数　　　: 001
'*  機能概要　: Finet参加仕入先かどうかを取得する
'*  引数　　　: vstrSiireCd  : 対象仕入先CD
'*      　　　: vblnFinetFlg : Finet参加区分(OUT) -- True:参加 False:不参加
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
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
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsFinet_Shiire(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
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
Function afIsFinet_Kigyo(vstrKigyoCd, ByRef vblnFinetFlg)
'************************************************************************
'*  関数名　　: afIsFinet_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: Finet参加企業かどうかを取得する
'*  引数　　　: vstrKigyoCd  : 対象企業CD
'*      　　　: vblnFinetFlg : Finet参加区分(OUT) -- True:参加 False:不参加
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()
	
	afIsFinet_Kigyo = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "  FROM M_企業修正 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & vstrKigyoCd
	xSql = xSql & "   AND FDB加入区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsFinet_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し ⇒ 参加していない
			vblnFinetFlg = False
		Case SQL_SUCCESS
			'データあり ⇒ 参加している
			vblnFinetFlg = True
	End Select
	
	'正常終了
	afIsFinet_Kigyo = True
End Function
%>

<%
Function afGetFcKbn(vstrKigyoCd, vstrTenpoCd, ByRef vstrFcKbn)
'************************************************************************
'*  関数名　　: afGetFcKbn() 
'*  版数　　　: 001
'*  機能概要　: 指定外食店舗のFC区分を取得する
'*  引数　　　: vstrKigyoCd  : 対象企業CD
'*      　　　: vstrTenpoCd  : 対象店舗CD
'*      　　　: vstrFcKbn    : FC区分(OUT) -- 0:直営店舗 1:FC店舗
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()
	
	afGetFcKbn = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 真FC区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & vstrKigyoCd
	xSql = xSql & "   AND 店舗CD = " & vstrTenpoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetFcKbn(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し(マスタデータ不備)
			apintErrCd = 80
			Exit Function
		Case SQL_SUCCESS
			'データあり
			vstrFcKbn = CStr(xarrTemp(0, 0))
	End Select
	
	'正常終了
	afGetFcKbn = True
End Function
%>



<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                           SQL取得(サブクエリ)
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afGetSubQuery_Shiire(vstrShiireCd, vintTransFlg)
'************************************************************************
'*  関数名		: afGetSubQuery_Shiire() 
'*  版数		: 004
'*  機能概要	: 検索対象の元となるサブクエリを取得
'*  引数		: vstrShiireCd : 仕入先CD
'*				: vintTransFlg : 遷移フラグ ("":ﾃﾞｰﾀ照会 "0":関連付けﾏｽﾀ(仕入先) "2":関連付けﾏｽﾀ(企業)
'*  戻り値		: サブクエリSQL
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/08/16 Ver 002 情報公開可能年月日を加味しないよう修正  by 土井
'*				: 2010/10/06 Ver 003 取扱終了日を検索条件とする場合の条件を修正
'*				: 2010/10/21 Ver 004 速度向上のためワークデータ登録を行わずサブクエリを返却するように修正 by 鈴木
'*				: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'*              : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
	Dim xSql
	Dim xblnFlgGFood	'業者食材検索フラグ
	Dim xblnFlgFinet	'Finet参加ﾌﾗｸﾞ
On Error Resume Next

	afGetSubQuery_Shiire = ""
	xblnFlgGFood = False
	
	'----------------------------------------------
	' SQL作成に必要なデータを取得
	'----------------------------------------------
	'ファイネットに参加しているかどうかを取得
	If Not afIsFinet_Shiire(vstrShiireCd, xblnFlgFinet) Then
		Exit Function
	End If
	
	'----------------------------------------------
	'　SQL作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '' AS 業者食材CD"
	xSql = xSql & "     , '' AS 業者食材名称"
	xSql = xSql & "     , 0 AS 業者CD"
	xSql = xSql & "     , '' AS 業者名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.FDBFLG AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.業者CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル存在フラグ Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.画像ファイル存在フラグ"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.品質非公開ﾌﾗｸﾞ AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.価格非公開ﾌﾗｸﾞ AS 価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB食品標準成分表登録ﾒｰｶｰ.ﾒｰｶｰCD,0) <> 0 THEN 2 ELSE 0  END AS 企業登録ﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.企業公開商品ﾌﾗｸﾞ AS 企業公開商品ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓FROM句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM (SELECT DISTINCT M_FDB商品情報_商品基本他.*"
	xSql = xSql & "             , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "                    THEN M_FDBﾒｰｶｰ登録商品.品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "                    ELSE 0 END AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "             , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "                    THEN M_FDBﾒｰｶｰ登録商品.価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "                    ELSE 0 END AS 価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "             , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "                    THEN 1"
	xSql = xSql & "                    ELSE 0 END AS FDBFLG"
	xSql = xSql & "             , M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ AS 企業公開商品ﾌﾗｸﾞ"
	xSql = xSql & "          FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_FDBASPIT使用期間 WITH(NOLOCK)"
	xSql = xSql & "            ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT M_FDBﾒｰｶｰ登録商品.*"
	xSql = xSql & "                  FROM M_FDBﾒｰｶｰ登録商品"
	xSql = xSql & "                 INNER JOIN" '※M_FDBﾒｰｶｰ登録商品で指定業者CDが0と自社CDと両方のデータがある場合、自社CDのデータを優先して取得する
	xSql = xSql & "                       (SELECT メーカーコード"
	xSql = xSql & "                             , メーカープライベートコード"
	xSql = xSql & "                             , 共通商品コード"
	xSql = xSql & "                             , MAX(指定業者CD) AS 指定業者CD"
	xSql = xSql & "                          FROM M_FDBﾒｰｶｰ登録商品 WK_TBL"
	xSql = xSql & "                         WHERE (指定業者CD = 0 OR 指定業者CD = " & vstrShiireCd & ")"
	xSql = xSql & "                           AND 非公開ﾌﾗｸﾞ = 0"
	xSql = xSql & "                         GROUP BY"
	xSql = xSql & "                              メーカーコード"
	xSql = xSql & "                            , メーカープライベートコード"
	xSql = xSql & "                            , 共通商品コード"
	xSql = xSql & "                       ) WK_TBL"
	xSql = xSql & "                    ON M_FDBﾒｰｶｰ登録商品.メーカーコード = WK_TBL.メーカーコード"
	xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
	xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.共通商品コード = WK_TBL.共通商品コード"
	xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.指定業者CD = WK_TBL.指定業者CD"
	xSql = xSql & "               ) M_FDBﾒｰｶｰ登録商品"
	xSql = xSql & "            ON M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBﾒｰｶｰ登録商品.メーカーコード"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBﾒｰｶｰ登録商品.共通商品コード"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "            ON M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_ﾕｰｻﾞ関連付け"
	xSql = xSql & "            ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾕｰｻﾞ関連付け.関連企業CD"
	xSql = xSql & "         WHERE ("
	'                              自社登録情報
	xSql = xSql & "                   M_FDB商品情報_商品基本他.業者CD = " & vstrShiireCd
	If Trim(CStr(Request("chkOnlySelfRegist"))) <> "ON" Then
		'                              メーカーがASPIT上で登録して、公開設定されている情報
		xSql = xSql & "                OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
		xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
		xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
		                                      'ASPIT使用開始日～ASPIT使用終了日＋1年
		xSql = xSql & "                    AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
		xSql = xSql & "                             THEN '0000/00/00'"
		xSql = xSql & "                             ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
		xSql = xSql & "                         END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		xSql = xSql & "                    AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
		xSql = xSql & "                             THEN '9999/99/99'"
		xSql = xSql & "                             ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
		xSql = xSql & "                         END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"
		xSql = xSql & "                   )"
		'                              関連づいているメーカーがASPIT上で登録した情報
		xSql = xSql & "                OR (    M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & "                    AND M_ﾕｰｻﾞ関連付け.企業CD =  " & vstrShiireCd
		xSql = xSql & "                   )"
		If xblnFlgFinet Then
			'                              ファイネットからの登録情報 ※業者がファイネットに参加している場合
			xSql = xSql & "                OR (    M_FDB商品情報_商品基本他.業者CD      = 0"
			xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ         = 1"
			xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ         = 0"
			xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD        = 0"
		    xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ   = 0"
			xSql = xSql & "                   )"
		Else
			'                              ファイネットからの登録情報 ※業者がファイネットに参加していない場合
			xSql = xSql & "                OR (    M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ         = 1"
			xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.指定業者CD IN(" & vstrShiireCd & ")"
		    xSql = xSql & "                    AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ   = 1"
			xSql = xSql & "                   )"		    
		End If
	End If
	xSql = xSql & "               )"
	if vintTransFlg <> "" Then '関連付けﾏｽﾀより遷移時→ASPIT使用開始日～ASPIT使用終了日＋1年（全体に対して絞り込み）
		xSql = xSql & "       AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
		xSql = xSql & "                THEN '0000/00/00'"
		xSql = xSql & "                ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
		xSql = xSql & "           END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		xSql = xSql & "       AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
		xSql = xSql & "                THEN '9999/99/99'"
		xSql = xSql & "                ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
		xSql = xSql & "           END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"	
	End If
	xSql = xSql & "       ) M_FDB商品情報_商品基本他"
	'Rev 14.7.10 add start
	'食品標準成分表
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_FDB食品標準成分表登録ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB食品標準成分表登録ﾒｰｶｰ.ﾒｰｶｰCD     = M_FDB商品情報_商品基本他.メーカーコード "
	'Rev 14.7.10 add end
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               業者CD"
	xSql = xSql & "             , メーカーコード"
	xSql = xSql & "             , メーカープライベートコード"
	xSql = xSql & "             , 共通商品コード"
	xSql = xSql & "             , CASE WHEN M_FDB画像情報.画像ファイル IS NOT NULL"
	xSql = xSql & "                    THEN 1"
	xSql = xSql & "                    ELSE 0 END AS 画像ファイル存在フラグ"
	xSql = xSql & "          FROM M_FDB画像情報 WITH(NOLOCK)"
	xSql = xSql & "         WHERE 画像区分 = 'G01'"
	xSql = xSql & "           AND (  業者CD  =  " & vstrShiireCd
	xSql = xSql & "                OR 業者CD = 0"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDB画像情報"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(2, vstrShiireCd, 0, CStr(Request("selKigyo")))
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 業者CD = " & vstrShiireCd
	'Rev 14.7.10 add start
	'取扱食材基準日
    If IsDate(Trim(Request("G_Kijyun_Year")) & "/" & Trim(Request("G_Kijyun_Month")) & "/" & Trim(Request("G_Kijyun_Day"))) Then
		xSql = xSql & "       AND IsNull(M_業者企業食材.取扱開始日, '9999/99/99') <= '" & Trim(Request("G_Kijyun_Year")) & "/" & Trim(Request("G_Kijyun_Month")) & "/" & Trim(Request("G_Kijyun_Day")) & "'"
		xSql = xSql & "       AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Trim(Request("G_Kijyun_Year")) & "/" & Trim(Request("G_Kijyun_Month")) & "/" & Trim(Request("G_Kijyun_Day")) & "'"
    End If
	'Rev 14.7.10 Add End
    xSql = xSql & "       ) M_業者企業食材"
	xSql = xSql & "    ON M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
	xSql = xSql & afGetSqlJoinFoodInfo()	'← その他の共通テーブルをJOIN
	'◆◇◆◇◆◇◆↓WHERE句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE 1=1"
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
    '企業名称
    If (Trim(Request("selKigyo")) <> "") And (Trim(Request("selKigyo")) <> "NOSELECT") Then
		xSql = xSql & "   AND M_業者企業食材.企業CD = " & Trim(Request("selKigyo"))
		xblnFlgGFood = True
    End If
    '業者食材コード - From
    If Trim(Request("txtGFoodCDFr")) <> "" Then
		xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & Trim(Request("txtGFoodCDFr")) & "'"
		xblnFlgGFood = True
    End If
    '業者食材コード - To
    If Trim(Request("txtGFoodCDTo")) <> "" Then
		xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & Trim(Request("txtGFoodCDTo")) & "'"
		xblnFlgGFood = True
    End If
    '業者食材名称
    If Trim(Request("txtGFoodName")) <> "" Then
		xblnFlgGFood = True
    End If
	'Rev 14.7.10 add start
	'FDB商品関連付有無
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case "0"
			'関連付け"有"の場合
			xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
		Case "1"
			'関連付け"無"の場合
			xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
		Case Else
			'関連付け"全て"の場合
			xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
			xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
			xSql = xSql & "       )"
	End Select
	'Rev 14.7.10 Add End
	'2014/07/10 Del Start
'    '取扱終了日
'	If (Trim(CStr(Request("chkAddNotHandling"))) <> "ON") And (xblnFlgGFood = True) Then
'		'チェックが無いかつ業者企業食材の情報による検索が行われる場合のみ、取扱日も検索条件とする
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
'	End If
	'2014/07/10 Del End
	xSql = xSql & afGetSearchSql_Common()	'←その他の共通検索実行 
	
	'----------------------------------------------
	'　SQL返却
	'----------------------------------------------
	afGetSubQuery_Shiire = xSql
	
End Function
%>

<%
Function afGetSubQuery_Kigyo_SelfRegist(vstrKigyoCd, vstrTenpoCd, vintTransFlg)
'************************************************************************
'*  関数名		: afGetSubQuery_Kigyo_SelfRegist() 
'*  版数		: 003
'*  機能概要	: 検索対象の元となるサブクエリを取得(企業/FDBログインの自社登録分)
'*  引数		: vstrKigyoCd : 企業CD
'*				: vstrTenpoCd : 店舗CD
'*				: vintTransFlg : 遷移フラグ ("":ﾃﾞｰﾀ照会 "0":関連付けﾏｽﾀ(仕入先) "2":関連付けﾏｽﾀ(企業)
'*  戻り値		: サブクエリSQL
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/08/16 Ver 002 情報公開可能年月日を加味しないよう修正  by 土井
'*				: 2010/10/21 Ver 003 速度向上のためワークデータ登録を行わずサブクエリを返却するように修正 by 鈴木
'*				: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
	Dim xSql
	Dim xblnFlgGFood		'業者食材検索フラグ
	Dim xblnFlgFinet		'Finet参加ﾌﾗｸﾞ
	Dim xstrTenpoFcKbn		'FC店舗ﾌﾗｸﾞ
	
On Error Resume Next

	afGetSubQuery_Kigyo_SelfRegist = ""
	xblnFlgGFood = False
	
	'----------------------------------------------
	' SQL作成に必要な情報を取得する
	'----------------------------------------------
	'ファイネットに参加しているかどうかを取得
	If Not afIsFinet_Kigyo(vstrKigyoCd, xblnFlgFinet) Then
		Exit Function
	End If
	'店舗ログインの場合、FC区分を取得
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		If Not afGetFcKbn(vstrKigyoCd, vstrTenpoCd, xstrTenpoFcKbn) Then
			Exit Function
		End If
	End If
	
	'----------------------------------------------
	' SQL作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       IsNull(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
	xSql = xSql & "     , IsNull(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
	xSql = xSql & "     , IsNull(M_業者企業食材.業者CD, 0) AS 業者CD"
	xSql = xSql & "     , M_仕入先.仕入先略称  AS 業者名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.企業CD AS 商品情報業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
	xSql = xSql & "     , 0 AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.企業CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.企業CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 1 AS 企業登録ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓FROM句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB画像情報_企業 M_FDB画像情報 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB画像情報.企業CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDBASPIT使用期間.企業CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
	xSql = xSql & afGetSqlJoinFoodInfo()	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN(企業登録)
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(3, vstrKigyoCd, 1, CStr(Request("selSiire")))
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品関連.変換業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
	xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
 	xSql = xSql & "    ON M_FDB商品関連.業者CD = M_仕入先.仕入先CD "
 	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	'店舗ログイン時のみの表示条件
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'非表示設定商品を取得
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vstrKigyoCd
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 1"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & xstrTenpoFcKbn & ")"
		'自店舗で使用可能な食材のみ表示
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vstrKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vstrTenpoCd
	End If
	'◆◇◆◇◆◇◆↓WHERE句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE ("
	'                         自社登録情報
	xSql = xSql & "           M_FDB商品情報_商品基本他.企業CD = " & vstrKigyoCd
	'                         自社取扱商品と結びついている商品情報
	xSql = xSql & "        OR M_業者企業食材.企業CD = " & vstrKigyoCd
	xSql = xSql & "       )"
	
	if vintTransFlg <> "" Then '関連付けﾏｽﾀより遷移時→ASPIT使用開始日～ASPIT使用終了日
		xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
		xSql = xSql & "            THEN '0000/00/00'"
		xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
		xSql = xSql & "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
		xSql = xSql & "            THEN '9999/99/99'"
		xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
		xSql = xSql & "       END >= '" & Format(now(),"yyyy/mm/dd") & "'"	
	End If	
	
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
	'FDBログイン時のみ
	If CStr(request("hidKbn")) = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	'仕入先名称
	If (Trim(CStr(Request("selSiire"))) <> "NOSELECT") And (Trim(CStr(Request("selSiire"))) <> "") Then
	    xSql = xSql & " AND M_業者企業食材.業者CD = " & Trim(Request("selSiire"))
	    xblnFlgGFood = True
	End If
	'大分類
	If (Trim(Request("selMacroTax")) <> "") And (Trim(Request("selMacroTax")) <> "NOSELECT") Then
	    xSql = xSql & " AND M_企業食材.大分類CD = " & Trim(Request("selMacroTax"))
	    xblnFlgGFood = True
	End If
	'企業食材コード - From
	If Trim(Request("txtKFoodCDFr")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(Request("txtKFoodCDFr")) & "'"
	    xblnFlgGFood = True
	End If
	'企業食材コード - To
	If Trim(Request("txtKFoodCDTo")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(Request("txtKFoodCDTo")) & "'"
	    xblnFlgGFood = True
	End If
	'FDB商品関連付有無
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case "0"
			'関連付け"有"の場合
			'xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
			xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			'Rev 14.7.10 Add Start
			'取扱食材基準日
			If IsDate(Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day"))) Then
				xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '9999/99/99') <= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
				xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
		    End If
			'Rev 14.7.10 Add End
		Case "1"
			'関連付け"無"の場合
			'xSql = xSql & "   AND (   M_業者企業食材.商品情報管理区分 = 1"
			'xSql = xSql & "        OR M_業者企業食材.企業CD Is Null"
			'xSql = xSql & "       )"
			xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
		Case Else
			'関連付け"全て"の場合
			If Request("rdoSansyou") = P_CON_SEARCH_KUBUN_MINE Then
				xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			Else
				xSql = xSql & "   AND (   (M_業者企業食材.企業CD Is Not Null"
				'取扱食材基準日
				If IsDate(Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day"))) Then
					xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '9999/99/99') <= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
					xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
			    End If
				xSql = xSql & "       ) OR M_FDB商品関連.メーカーコード Is Null"
				xSql = xSql & "       )"
			End If
	End Select
	'店舗ログイン時、非表示設定商品を対象から除く
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
	End If
	'2014/07/10 Del Start
'	'取扱終了日
'	If (Trim(CStr(Request("chkAddNotHandling"))) <> "ON") And (xblnFlgGFood = True) Then
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
'	End If
	'2014/07/10 Del End
	xSql = xSql & afGetSearchSql_Common()	'← その他の共通検索実行
	
	'----------------------------------------------
	' SQL返却
	'----------------------------------------------
	afGetSubQuery_Kigyo_SelfRegist = xSql
	
End Function
%>

<%
Function afGetSubQuery_Kigyo_Public(vstrKigyoCd, vstrTenpoCd)
'************************************************************************
'*  関数名		: afGetSubQuery_Kigyo_Public() 
'*  版数		: 003
'*  機能概要	: 検索対象の元となるサブクエリを取得(企業/FDBログイン向け公開分)
'*  引数		: vstrKigyoCd : 企業CD
'*				: vstrTenpoCd : 店舗CD
'*  戻り値		: サブクエリSQL
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/08/16 Ver 002 情報公開可能年月日を加味しないよう修正  by 土井
'*				: 2010/10/21 Ver 003 速度向上のためワークデータ登録を行わずサブクエリを返却するように修正 by 鈴木
'*				: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 14.7.10 食の安心情報２次対応 by 鶴田（土井）
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
	Dim xSql
	Dim xstrTenpoFcKbn		'FC店舗ﾌﾗｸﾞ

On Error Resume Next

	afGetSubQuery_Kigyo_Public = ""
	
	'自社登録商品のみの場合、空文字を返却
	'Rev 14.7.10 edit 
	'If Trim(CStr(Request("chkOnlySelfRegist"))) = "ON" Then
	'	Exit Function
	'End If
	
	'----------------------------------------------
	'　SQL作成に必要な情報を取得する
	'----------------------------------------------
	'店舗ログインの場合、FC区分を取得
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		If Not afGetFcKbn(vstrKigyoCd, vstrTenpoCd, xstrTenpoFcKbn) Then
			Exit Function
		End If
	End If
	
	'----------------------------------------------
	' SQL作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
	xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
	xSql = xSql & "     , ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD"
	xSql = xSql & "     , ISNULL(M_仕入先.仕入先略称, '') AS 業者名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.業者CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB公開商品.品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB公開商品.価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB食品標準成分表登録ﾒｰｶｰ.ﾒｰｶｰCD,0) <> 0 THEN 2 ELSE 0  END AS 企業登録ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓FROM句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM (SELECT M_FDB公開商品.*"
	xSql = xSql & "          FROM M_FDB公開商品 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDB公開商品 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_FDB公開商品.業者CD                     = WK_TBL.業者CD"
	xSql = xSql & "                   AND M_FDB公開商品.メーカーコード             = WK_TBL.メーカーコード"
	xSql = xSql & "                   AND M_FDB公開商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
	xSql = xSql & "                   AND M_FDB公開商品.共通商品コード             = WK_TBL.共通商品コード"
	xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vstrKigyoCd
	xSql = xSql & "                        OR WK_TBL.企業CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDB公開商品.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "               )"
	'企業ﾛｸﾞｲﾝ関連付ﾏｽﾀ遷移時、該当業者CD or ﾒｰｶｰ登録商品のみ用いる
	If Trim(Cstr(Request("hidKanrenGyoshaCD"))) <> "" Then
	xSql = xSql & "         AND (   M_FDB公開商品.業者CD = " & Trim(Cstr(Request("hidKanrenGyoshaCD")))
	xSql = xSql & "              OR M_FDB公開商品.業者CD = 0 )"
	End If
	xSql = xSql & "       ) M_FDB公開商品"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他"
	xSql = xSql & "    ON M_FDB公開商品.業者CD                     = M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "   AND M_FDB公開商品.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB公開商品.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB画像情報 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBASPIT使用期間 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
	xSql = xSql & afGetSqlJoinFoodInfo()	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (" & afGetSqlJoinTableFdbToFood(3, vstrKigyoCd, 0, CStr(Request("selSiire")))
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
	xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
 	xSql = xSql & "    ON M_FDB商品関連.業者CD = M_仕入先.仕入先CD "
 	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	'xSql = xSql & "  LEFT JOIN"
	'xSql = xSql & "       M_FDB商品関連_企業 WITH(NOLOCK)"
	'xSql = xSql & "    ON M_業者企業食材.業者CD     = M_FDB商品関連_企業.業者CD"
	'xSql = xSql & "   AND M_業者企業食材.企業CD     = M_FDB商品関連_企業.企業CD"
	'xSql = xSql & "   AND M_業者企業食材.業者食材CD = M_FDB商品関連_企業.業者食材CD"
	'Rev 14.7.10 add start
	'食品標準成分表
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_FDB食品標準成分表登録ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB食品標準成分表登録ﾒｰｶｰ.ﾒｰｶｰCD     = M_FDB商品情報_商品基本他.メーカーコード "
	'Rev 14.7.10 add end
	'店舗ログイン時のみの表示条件
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'非表示設定商品を取得
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vstrKigyoCd
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 0"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & xstrTenpoFcKbn & ")"
		'自店舗で使用可能な食材のみ表示
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vstrKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vstrTenpoCd
	End If
	'◆◇◆◇◆◇◆↓WHERE句↓◆◇◆◇◆◇◆
	'自企業が商品情報登録を行っていない業者食材のみ対象 ※自企業登録商品情報を優先
	'xSql = xSql & " WHERE M_FDB商品関連_企業.業者CD Is Null"
	'ASPIT使用期間内の商品のみ対象→ASPIT使用開始日～ASPIT使用終了日+1年
	xSql = xSql & " WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql & "            THEN '0000/00/00'"
	xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql & "            THEN '9999/99/99'"
	xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql & "        END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
	'FDBログイン時のみ
	If CStr(request("hidKbn")) = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	'仕入先名称
	If (Trim(CStr(Request("selSiire"))) <> "NOSELECT") And (Trim(CStr(Request("selSiire"))) <> "") Then
	    xSql = xSql & " AND M_業者企業食材.業者CD = " & Trim(Request("selSiire"))
	End If
'	'取扱終了日
'	If Trim(CStr(Request("chkAddNotHandling"))) <> "ON" Then
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
'		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
'	End If
	'大分類
	If (Trim(CStr(Request("selMacroTax"))) <> "") And (Trim(CStr(Request("selMacroTax"))) <> "NOSELECT") Then
	    xSql = xSql & " AND M_企業食材.大分類CD = " & Trim(Request("selMacroTax"))
	End If
	'企業食材コード - From
	If Trim(CStr(Request("txtKFoodCDFr"))) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(Request("txtKFoodCDFr")) & "'"
	End If
	'企業食材コード - To
	If Trim(CStr(Request("txtKFoodCDTo"))) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(Request("txtKFoodCDTo")) & "'"
	End If
	'商品関連付有無
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case "0"
			'関連付け"有"の場合
			xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			'取扱食材基準日
			If IsDate(Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day"))) Then
				xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '9999/99/99') <= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
				xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
			End If
		Case "1"
			'関連付け"無"の場合
			xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
		Case Else
			'関連付け"全て"の場合
			If Request("rdoSansyou") = P_CON_SEARCH_KUBUN_MINE Then
				xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			Else
				xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
				xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
				xSql = xSql & "       )"
			End If
	End Select
	'店舗ログイン時、非表示設定商品は対象外
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
	End If
	xSql = xSql & afGetSearchSql_Common()	'← その他の共通検索実行
	
	'----------------------------------------------
	' SQL返却
	'----------------------------------------------
	afGetSubQuery_Kigyo_Public = xSql
	
End Function
%>

<%
Function afGetSubQuery_Maker(vstrMakerCd)
'************************************************************************
'*  関数名　　: afGetSubQuery_Maker() 
'*  版数　　　: 001
'*  機能概要　: 検索対象の元となるサブクエリを取得(メーカー)
'*  引数　　　: vstrMakerCd : メーカーコード
'*  戻り値　　: サブクエリのSql文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next

	afGetSubQuery_Maker = ""
	
	'----------------------------------------------
	' SQL作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '' AS 業者食材CD"
	xSql = xSql & "     , '' AS 業者食材名称"
	xSql = xSql & "     , 0 AS 業者CD"
	xSql = xSql & "     , '' AS 業者名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
	xSql = xSql & "     , 1 AS FDBFLG"
	xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓FROM句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               業者CD"
	xSql = xSql & "             , メーカーコード"
	xSql = xSql & "             , メーカープライベートコード"
	xSql = xSql & "             , 共通商品コード"
	xSql = xSql & "          FROM M_FDB画像情報 WITH(NOLOCK)"
	xSql = xSql & "         WHERE 画像区分 = 'G01'"
	xSql = xSql & "           AND 業者CD = 0"
	xSql = xSql & "           AND 画像ファイル IS NOT NULL"
	xSql = xSql & "       ) M_FDB画像情報"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
	xSql = xSql & afGetSqlJoinFoodInfo()	'← その他の共通テーブルをJOIN
	'◆◇◆◇◆◇◆↓WHERE句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & vstrMakerCd
	xSql = xSql & afGetSearchSql_Common()	'← その他の共通検索実行
	
	'----------------------------------------------
	' SQL返却
	'----------------------------------------------
	afGetSubQuery_Maker = xSql

End Function
%>



<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                             SQL取得(JOIN句)
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afGetSqlJoinFoodInfo()
'************************************************************************
'*  関数名　　: afGetSqlJoinFoodInfo() 
'*  版数　　　: 001
'*  機能概要　: SQLのFDB情報テーブルJOIN部を取得する
'*  引数　　　: 無し
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	afGetSqlJoinFoodInfo = ""
	
	'SQLを作成
	xSql = ""
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード大分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード大分類.大分類CD " 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード中分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード中分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード中分類.中分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード小分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード小分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード小分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード小分類.小分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード細分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード細分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード細分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード細分類.小分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],5,2) = M_FDB_JICFSコード細分類.細分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB内容量単位 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.内容量単位コード = M_FDB内容量単位.単位CD"
	
	'SQLを返却
	afGetSqlJoinFoodInfo = xSql
	
End Function
%>


<%
Function afGetSqlJoinSearchFdbInfo(vintKigyoFlg)
'************************************************************************
'*  関数名		: afGetSqlJoinSearchFdbInfo() 
'*  版数		: 002
'*  機能概要	: SQLの検索用FDB情報テーブルJOIN部を取得する
'*  引数		: vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*  戻り値		: SQL文字列
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/11/11 Ver 002 M_FDB画像情報を追加 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xarrFdbTable(12)
	xarrFdbTable(0)  = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	xarrFdbTable(1)  = "M_FDB商品情報_価格他"
	xarrFdbTable(2)  = "M_FDB商品情報_品質詳細"
	xarrFdbTable(3)  = "M_FDB商品情報_品質詳細2"
	xarrFdbTable(4)  = "M_FDB商品情報_品質一般"
	xarrFdbTable(5)  = "M_FDB商品情報_表示1"
	xarrFdbTable(6)  = "M_FDB商品情報_表示2"
	xarrFdbTable(7)  = "M_FDB商品情報_表示用栄養成分"
	xarrFdbTable(8)  = "M_FDB商品情報_計算用栄養成分"
	xarrFdbTable(9)  = "M_FDBASPIT使用期間"
	xarrFdbTable(10) = "M_FDBITF情報"
	xarrFdbTable(11) = "M_FDB内訳情報"
	xarrFdbTable(12) = "M_FDB画像情報"
	
	afGetSqlJoinSearchFdbInfo = ""
	
	xSql = ""
	For xIdx = 0 To UBound(xarrFdbTable)
		xSql = xSql & "  LEFT JOIN"
		
		If xIdx = 0 Then
		    xSql = xSql & " ( SELECT "
		    xSql = xSql & " 	 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカーコード] "
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカープライベートコード] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[共通商品コード] "
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：小麦] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：そば] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：卵] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：乳] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：落花生] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[推奨以下のアレルギー物質確認実施] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：あわび] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いか] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いくら] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：えび] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：オレンジ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：かに] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：キウイフルーツ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：牛肉] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：くるみ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さけ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さば] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：大豆] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：鶏肉] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：豚肉] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：まつたけ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：もも] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：やまいも] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：りんご] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ゼラチン] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：バナナ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：魚介類] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え区分] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え表示の有無] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え義務表示] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：カシューナッツ] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ごま] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：アーモンド] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[ﾕｰｻﾞID] " 
			xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[更新日付] " 
		    
		
		    If vintKigyoFlg <> 1 Then
				'卸/ﾒｰｶｰ登録
				xSql = xSql & " ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[業者CD] " 
				xSql = xSql & " FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
			Else
				'企業登録
				xSql = xSql & " ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[企業CD] " 
				xSql = xSql & " FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
			End If
			
			xSql = xSql & " LEFT JOIN "

			If vintKigyoFlg <> 1 Then
				'卸/ﾒｰｶｰ登録
				xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
				xSql = xSql & " ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD= M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD "
			Else
				'企業登録
				xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
				xSql = xSql & " ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD= M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.企業CD "

			End If
			
		    xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード "
		    xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード "
		    xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード "
			xSql = xSql	& "   AND EXISTS"
	        xSql = xSql	& "     (SELECT *"
	        xSql = xSql	& "      FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	        xSql = xSql	& "      WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql	& "      AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql	& "      )"	
	        
	        xSql = xSql & " ) AS M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
	        
	        If vintKigyoFlg <> 1 Then
				'卸/ﾒｰｶｰ登録
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD "
			Else
				'企業登録
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD "
			End If
	        
		Else
		
			If vintKigyoFlg <> 1 Then
				'卸/ﾒｰｶｰ登録
				xSql = xSql & "       " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = " & xarrFdbTable(xIdx) & ".業者CD "
			Else
				'企業登録
				xSql = xSql & "       " & xarrFdbTable(xIdx) & "_企業 " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
				xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = " & xarrFdbTable(xIdx) & ".企業CD "
			End If
		
		End If
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = " & xarrFdbTable(xIdx) & ".メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & xarrFdbTable(xIdx) & ".メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = " & xarrFdbTable(xIdx) & ".共通商品コード "
		If xIdx = 12 Then
			xSql = xSql & "   AND " & xarrFdbTable(xIdx) & ".画像区分 = 'G01' "
		End If
	Next
	
	afGetSqlJoinSearchFdbInfo = xSql
End Function
%>

<%
Function afGetSqlJoinTableFdbToFood(vintMode, vlngKigyoCode, vintFlgKigyoRegist, vstrConditionKigyoCode)
'************************************************************************
'*  関数名		: afGetSqlJoinTableFdbToFood() 
'*  版数		: 001
'*  機能概要	: FDB商品情報と食材情報の関連付け用のサブクエリを取得する
'*  引数		: vintMode                : 処理モード(2:仕入先 3:企業)
'*				: vlngKigyoCode           : 企業コード
'*				: vintFlgKigyoRegist      : 企業登録フラグ(0:仕入先/メーカー登録情報 1:企業登録情報 2:両方)
'*              : vstrConditionKigyoCode  : 企業コード(画面選択企業/仕入先CD vintMode=2の場合、選択企業 vintMode=3の場合、選択仕入先 となる。全て選択時は、企業名称：NOSELECT 仕入先名称：空、fmf030・fmf100より遷移時もNOSELECT or 空)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: 2010/11/17 Ver 001 新規作成  by 鈴木
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
	Dim xSql
	afGetSqlJoinTableFdbToFood = ""
	
	'SQLを作成
	xSql = ""
	Select Case CStr(vintMode)
		Case "2"	'仕入先の場合
			xSql = xSql & "SELECT 企業CD"
			xSql = xSql & "     , 業者CD"
			xSql = xSql & "     , 業者食材CD"
			xSql = xSql & "     , CASE WHEN FDBFLG = 1"
			xSql = xSql & "            THEN 0"
			xSql = xSql & "            ELSE 業者CD"
			xSql = xSql & "        END AS 変換業者CD"
			xSql = xSql & "     , メーカーコード"
			xSql = xSql & "     , メーカープライベートコード"
			xSql = xSql & "     , 共通商品コード"
			xSql = xSql & "     , 0 AS 企業登録FLG"
			xSql = xSql & "  FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & " WHERE 業者CD = " & vlngKigyoCode
            '選択企業名称が全て以外の場合
            If vstrConditionKigyoCode <> "NOSELECT" and vstrConditionKigyoCode <> "" Then
                xSql = xSql & "   AND (M_FDB商品関連.企業CD = " & vstrConditionKigyoCode
                xSql = xSql & "        OR M_FDB商品関連.企業CD = 0)"
            End If
		Case "3"	'企業の場合
			xSql = xSql & "SELECT IsNull(M_FDB商品関連_企業.企業CD                    , M_FDB商品関連.企業CD                    ) AS 企業CD"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.業者CD                    , M_FDB商品関連.業者CD                    ) AS 業者CD"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.業者食材CD                , M_FDB商品関連.業者食材CD                ) AS 業者食材CD"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.変換業者CD                , M_FDB商品関連.変換業者CD                ) AS 変換業者CD"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.メーカーコード            , M_FDB商品関連.メーカーコード            ) AS メーカーコード"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.メーカープライベートコード, M_FDB商品関連.メーカープライベートコード) AS メーカープライベートコード"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.共通商品コード            , M_FDB商品関連.共通商品コード            ) AS 共通商品コード"
			xSql = xSql & "     , IsNull(M_FDB商品関連_企業.企業登録FLG               , M_FDB商品関連.企業登録FLG               ) AS 企業登録FLG"
			xSql = xSql & "  FROM (SELECT 企業CD"
			xSql = xSql & "             , 業者CD"
			xSql = xSql & "             , 業者食材CD"
			xSql = xSql & "             , CASE WHEN FDBFLG = 1"
			xSql = xSql & "                    THEN 0"
			xSql = xSql & "                    ELSE CASE WHEN TBLFLG = 0"
			xSql = xSql & "                              THEN 業者CD"
			xSql = xSql & "                              ELSE 企業CD"
			xSql = xSql & "                          END"
			xSql = xSql & "                END AS 変換業者CD"
			xSql = xSql & "             , メーカーコード"
			xSql = xSql & "             , メーカープライベートコード"
			xSql = xSql & "             , 共通商品コード"
			xSql = xSql & "             , CASE WHEN TBLFLG = 0 THEN 0 ELSE 1 END AS 企業登録FLG"
			xSql = xSql & "          FROM M_FDB商品関連_企業 WITH(NOLOCK)"
			xSql = xSql & "         WHERE 企業CD = " & vlngKigyoCode
            '選択仕入先名称が全て以外の場合
            If vstrConditionKigyoCode <> "NOSELECT" and vstrConditionKigyoCode <> "" Then
                xSql = xSql & "   AND M_FDB商品関連_企業.業者CD = " & vstrConditionKigyoCode
            End If
			xSql = xSql & "       ) M_FDB商品関連_企業"
			xSql = xSql & "  FULL JOIN"
			xSql = xSql & "       (SELECT " & vlngKigyoCode & " AS 企業CD"
			xSql = xSql & "             , M_FDB商品関連.業者CD"
			xSql = xSql & "             , M_FDB商品関連.業者食材CD"
			xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END AS 変換業者CD"
			xSql = xSql & "             , M_FDB商品関連.メーカーコード"
			xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "             , M_FDB商品関連.共通商品コード"
			xSql = xSql & "             , 0 AS 企業登録FLG"
			xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               (SELECT 業者CD"
			xSql = xSql & "                     , MAX(企業CD) AS 企業CD"
			xSql = xSql & "                     , 業者食材CD"
			xSql = xSql & "                  FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "                 WHERE 企業CD = 0 OR 企業CD = " & vlngKigyoCode
			xSql = xSql & "                 GROUP BY"
			xSql = xSql & "                       業者CD"
			xSql = xSql & "                     , 業者食材CD"
			xSql = xSql & "               ) WK_TBL"
			xSql = xSql & "            ON M_FDB商品関連.業者CD = WK_TBL.業者CD"
			xSql = xSql & "           AND M_FDB商品関連.企業CD = WK_TBL.企業CD"
			xSql = xSql & "           AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
			xSql = xSql & "       ) M_FDB商品関連"
			xSql = xSql & "    ON M_FDB商品関連_企業.変換業者CD                 = M_FDB商品関連.変換業者CD"
			xSql = xSql & "   AND M_FDB商品関連_企業.メーカーコード             = M_FDB商品関連.メーカーコード"
			xSql = xSql & "   AND M_FDB商品関連_企業.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "   AND M_FDB商品関連_企業.共通商品コード             = M_FDB商品関連.共通商品コード"
			Select Case CStr(vintFlgKigyoRegist)
				Case "0"
					xSql = xSql & " WHERE IsNull(M_FDB商品関連_企業.企業登録FLG, M_FDB商品関連.企業登録FLG) = 0"
				Case "1"
					xSql = xSql & " WHERE IsNull(M_FDB商品関連_企業.企業登録FLG, M_FDB商品関連.企業登録FLG) = 1"
			End Select
	End Select
	
	'SQLを返却
	afGetSqlJoinTableFdbToFood = xSql
	
End Function
%>


<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                            SQL取得(WHERE句)
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afGetSearchSql_Common()
'************************************************************************
'*  関数名　　: afGetSearchSql_Common() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の共通部分のSQLを返却する
'*  引数　　　: 無し
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	afGetSearchSql_Common = ""
	
	xSql = ""
	'メーカーコード - From
    If Trim(Request("txtMakerCDFr")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード >= '" & Trim(Request("txtMakerCDFr")) & "'"
    End If
    'メーカーコード - To
    If Trim(Request("txtMakerCDTo")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード <= '" & Trim(Request("txtMakerCDTo")) & "'"
    End If
'2014/07/10 Upd Start
'	'メーカープライベートコード - From
'    If Trim(Request("txtMakerPrivateCDFr")) <> "" Then
'		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード >= '" & Trim(Request("txtMakerPrivateCDFr")) & "'"
'    End If
'    'メーカープライベートコード - To
'    If Trim(Request("txtMakerPrivateCDTo")) <> "" Then
'		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード <= '" & Trim(Request("txtMakerPrivateCDTo")) & "'"
'    End If

	If Trim(Request("rdoMakerPrivateCD")) = P_CON_SEARCH_KUBUN_ATAI Then
		'メーカープライベートコード - From
    	If Trim(Request("txtMakerPrivateCDFr")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Trim(Request("txtMakerPrivateCDFr")) & "'"
	    End If
	ElseIf Trim(Request("rdoMakerPrivateCD")) = P_CON_SEARCH_KUBUN_HANI Then
		'メーカープライベートコード - From To
	    If Trim(Request("txtMakerPrivateCDFr")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード >= '" & Trim(Request("txtMakerPrivateCDFr")) & "'"
		End If
	    'メーカープライベートコード - To
		If Trim(Request("txtMakerPrivateCDTo")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード <= '" & Trim(Request("txtMakerPrivateCDTo")) & "'"
	    End If
    End If

'2014/07/10 Upd End
'2014/07/10 Upd Start
'    '共通商品コード - From
'    If Trim(Request("txtCommonGoodsCDFr")) <> "" Then
'		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード >= '" & Trim(Request("txtCommonGoodsCDFr")) & "'"
'    End If
'    '共通商品コード - To
'    If Trim(Request("txtCommonGoodsCDTo")) <> "" Then
'		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード <= '" & Trim(Request("txtCommonGoodsCDTo")) & "'"
'    End If
	If Trim(Request("rdoCommonGoodsCD")) = P_CON_SEARCH_KUBUN_ATAI Then
	    '共通商品コード - From
    	If Trim(Request("txtCommonGoodsCDFr")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = '" & Trim(Request("txtCommonGoodsCDFr")) & "'"
	    End If
	ElseIf Trim(Request("rdoCommonGoodsCD")) = P_CON_SEARCH_KUBUN_HANI Then
	    '共通商品コード - From
		If Trim(Request("txtCommonGoodsCDFr")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード >= '" & Trim(Request("txtCommonGoodsCDFr")) & "'"
		End If
		'共通商品コード - To
		If Trim(Request("txtCommonGoodsCDTo")) <> "" Then
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード <= '" & Trim(Request("txtCommonGoodsCDTo")) & "'"
	    End If
    End If
'2014/07/10 Upd End
	'最終更新日付
	If IsDate(Trim(CStr(Request("txtLastUpdateYear"))) & "/" & Trim(CStr(Request("selLastUpdateMonth"))) & "/" & Trim(CStr(Request("selLastUpdateDay")))) Then
		xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
		xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
		xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
		xSql = xSql & "                    ELSE '9999/99/99'"
		xSql = xSql & "                END "
		xSql = xSql & "      END >= '" & Format(Request("txtLastUpdateYear") & "/" & Request("selLastUpdateMonth") & "/" & Request("selLastUpdateDay"), "yyyy/mm/dd") & "'"
	End If
	
	afGetSearchSql_Common = xSql
End Function
%>

<%
Function afGetSearchSql_ShohinInfo(vintMode, vstrSysDate)
'************************************************************************
'*  関数名　　: afGetSearchSql_ShohinInfo() 
'*  機能概要　: 商品情報検索条件のSQLを返却する
'*  引数　　　: vintMode       : 処理モード
'*      　　　: vstrSysDate    : ワーク作成システム日付
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2010/10/21 Ver 001 新規作成  by 鈴木
'*            : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
	Dim xSql
	
	afGetSearchSql_ShohinInfo = ""
	
	xSql = ""
	'▽ 業者食材名称
	If vintMode = P_CON_MODE_SHIIRE Then
		Dim xstrTxtGFoodName	'あいまい検索テキスト入力
		xstrTxtGFoodName = Trim(CStr(Request("txtGFoodName")))
		xSql = xSql & afGetSearchSql_GFoodName(xstrTxtGFoodName)
	End If
	'▽ 企業食材名称
	If (vintMode = P_CON_MODE_KIGYO) Then
		Dim xstrTxtKFoodName	'あいまい検索テキスト入力
		xstrTxtKFoodName = Trim(CStr(Request("txtKFoodName")))
		xSql = xSql & afGetSearchSql_ShokuzaiName(xstrTxtKFoodName)
	End If
	'▽ 仕入実績
	xSql = xSql & afGetSearchSql_ShiireJisseki("WM_FDB商品情報")
	'▽ 商品名称
	Dim xstrTxtShohinName	'あいまい検索テキスト入力
	Dim xstrRdoShohinName	'検索区分
	xstrTxtShohinName = Trim(CStr(Request("txtShohinName")))
	xstrRdoShohinName = Trim(CStr(Request("rdoShohinName")))
	If xstrRdoShohinName = "" Then
		xstrRdoShohinName = P_CON_SEARCH_KUBUN_OR
	End If
	xSql = xSql & afGetSearchSql_ShohinName(xstrTxtShohinName, xstrRdoShohinName)
	'▽ 規格
	Dim xstrTxtKikaku		'あいまい検索テキスト入力
	Dim xstrRdoKikaku		'検索区分
	xstrTxtKikaku = Trim(CStr(Request("txtKikaku")))
	xstrRdoKikaku = Trim(CStr(Request("rdoKikaku")))
	If xstrRdoKikaku = "" Then
		xstrRdoKikaku = P_CON_SEARCH_KUBUN_OR
	End If
	xSql = xSql & afGetSearchSql_Kikaku(xstrTxtKikaku, xstrRdoKikaku)
	'▽ メーカー名
	Dim xstrMakerName		'マルチセレクト選択項目リスト
	xstrMakerName = Trim(CStr(Request("hidMakerName")))
	xSql = xSql & afGetSearchSql_MakerName(xstrMakerName)
	'▽ JICFSカテゴリ
	Dim xstrJicfs			'マルチセレクト選択項目リスト
	xstrJicfs = Trim(CStr(Request("hidJICFS")))
	xSql = xSql & afGetSearchSql_Jicfs(xstrJicfs)
	'▽ アレルゲン
	Dim xstrSelAllergen		'検索区分
	Dim xstrChkAllergen		'チェック項目リスト
	Dim xstrChkContami		'コンタミ検索チェック
	xstrSelAllergen = Trim(CStr(Request("selAllergen")))
	xstrChkAllergen = Trim(Cstr(Request("checkAllergen")))
	xstrChkContami  = Trim(CStr(Request("chkContami")))
	xSql = xSql & afGetSearchSql_Allergen(xstrSelAllergen, xstrChkAllergen, xstrChkContami)
	'▽ 原産国
	Dim xstrSelGensanCu		'セレクトボックス選択項目
	Dim xstrTxtGensanCu		'あいまい検索テキスト入力
	Dim xstrChkGensanCu		'含まないチェック
	xstrSelGensanCu = Trim(CStr(Request("selGensanCu")))
	xstrTxtGensanCu = Trim(CStr(Request("txtGensanCu")))
	xstrChkGensanCu = Trim(CStr(Request("chkGensanCu")))
	xSql = xSql & afGetSearchSql_GensanCu(xstrSelGensanCu, xstrTxtGensanCu, xstrChkGensanCu)
	'▽ 原材料
	Dim xstrTxtGenzairyo	'あいまい検索テキスト入力
	Dim xstrRdoGenzairyo	'検索区分
	xstrTxtGenzairyo = Trim(CStr(Request("txtGenzairyo")))
	xstrRdoGenzairyo = Trim(CStr(Request("rdoGenzairyo")))
	If xstrRdoGenzairyo = "" Then
		xstrRdoGenzairyo = P_CON_SEARCH_KUBUN_OR
	End If
	xSql = xSql & afGetSearchSql_Genzairyo(xstrTxtGenzairyo, xstrRdoGenzairyo)
	'▽ 原材料原産地
	Dim xstrTxtGenzairyoGensanCu	'あいまい検索テキスト入力
	Dim xstrRdoGenzairyoGensanCu	'検索区分
	xstrTxtGenzairyoGensanCu = Trim(CStr(Request("txtGenzairyoGensanCu")))
	xstrRdoGenzairyoGensanCu = Trim(CStr(Request("rdoGenzairyoGensanCu")))
	If xstrRdoGenzairyoGensanCu = "" Then
		xstrRdoGenzairyoGensanCu = P_CON_SEARCH_KUBUN_OR
	End If
	xSql = xSql & afGetSearchSql_GenzairyoGensanCu(xstrTxtGenzairyoGensanCu, xstrRdoGenzairyoGensanCu)
	'▽ 主原料
	Dim xstrSelShgenryo			'セレクトボックス選択項目
	xstrSelShgenryo = Trim(CStr(Request("selShgenryo")))
	xSql = xSql & afGetSearchSql_Shgenryo(xstrSelShgenryo)
	'▽ 最終更新日付
	Dim xstrTxtLastUpdateYear	'セレクトボックス選択項目
	Dim xstrSelLastUpdateMonth	'セレクトボックス選択項目
	Dim xstrSelLastUpdateDay	'セレクトボックス選択項目
	xstrTxtLastUpdateYear  = Trim(CStr(Request("txtLastUpdateYear")))
	xstrSelLastUpdateMonth = Trim(CStr(Request("selLastUpdateMonth")))
	xstrSelLastUpdateDay   = Trim(CStr(Request("selLastUpdateDay")))
	xSql = xSql & afGetSearchSql_LastUpdateDate(xstrTxtLastUpdateYear, xstrSelLastUpdateMonth, xstrSelLastUpdateDay)
	'▽ 必須項目絞込
	Dim xstrChkMustItemInputed		'チェックボックス
	Dim xstrChkMustItemUnInputed	'チェックボックス
	xstrChkMustItemInputed   = Trim(CStr(Request("chkMustItemInputed")))
	xstrChkMustItemUnInputed = Trim(CStr(Request("chkMustItemUnInputed")))
	xSql = xSql & afGetSearchSql_MustItem(vstrSysDate, xstrChkMustItemInputed, xstrChkMustItemUnInputed)
	'▽ PB/NB分類CD項目絞込 ※企業食材マスタ画面からの利用時のみ有効
	Dim xstrRdoPBNB
	xstrRdoPBNB = Trim(CStr(Request("rdoPBNB")))
	xSql = xSql & afGetSearchSql_PbNb(xstrRdoPBNB)
	
	'SQLを返却
	afGetSearchSql_ShohinInfo = xSql
	
End Function
%>

<%
Function afGetSearchSql_GFoodName(vstrInputText)
'************************************************************************
'*  関数名　　: afGetSearchSql_GFoodName() 
'*  版数　　　: 001
'*  機能概要　: 業者食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrInputText <> "" Then
		xSql = xSql & " AND (   M_業者企業食材.業者食材名称   Like '%" & vstrInputText & "%'"
		xSql = xSql & "      OR M_業者企業食材.業者食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
		xSql = xSql & "     )"
	End If
	
	'SQL文を返却
	afGetSearchSql_GFoodName = xSql
	
End Function
%>

<%
Function afGetSearchSql_ShokuzaiName(vstrInputText)
'************************************************************************
'*  関数名　　: afGetSearchSql_ShokuzaiName() 
'*  版数　　　: 001
'*  機能概要　: 企業食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrInputText <> "" Then
		xSql = xSql & " AND (   M_企業食材.企業食材名称   Like '%" & vstrInputText & "%'"
		xSql = xSql & "      OR M_企業食材.企業食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
		xSql = xSql & "     )"
	End If
	
	'SQL文を返却
	afGetSearchSql_ShokuzaiName = xSql
	
End Function
%>

<%
Function afGetSearchSql_ShiireJisseki(vTableName)
'************************************************************************
'*  関数名    : afGetSearchSql_ShiireJisseki() 
'*  機能概要  : 仕入実績の検索条件SQLを取得する
'*  引数      : vTableName : 業者CD、業者食材CDのJOIN先テーブル名（WM_FDB商品情報 or M_業者企業食材）
'*  戻り値    : " AND (条件) "という型式のSQL文
'*  備考      :
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrKikanKbn    '期間区分
	Dim xstrKikanFrom   '期間From
	Dim xstrKikanTo     '期間To
	Dim xstrChiku       '地区マルチセレクト選択リスト
	Dim xstrGyotai      '業態マルチセレクト選択リスト
	Dim xstrTenpo       '店舗マルチセレクト選択リスト
	Dim xstrBumon       '部門マルチセレクト選択リスト
	
	afGetSearchSql_ShiireJisseki = ""
	
	'引継値取得
	xstrKikanKbn   = Trim(CStr(Request("hidKikanKbn")))
	xstrKikanFrom  = Trim(CStr(Request("hidKikanFrom_Year"))) & "/" & Trim(CStr(Request("hidKikanFrom_Month"))) & "/" & Trim(CStr(Request("hidKikanFrom_Day")))
	xstrKikanTo    = Trim(CStr(Request("hidKikanTo_Year"))) & "/" & Trim(CStr(Request("hidKikanTo_Month"))) & "/" & Trim(CStr(Request("hidKikanTo_Day")))
	xstrChiku      = Trim(CStr(Request("hidChiku")))
	xstrGyotai     = Trim(CStr(Request("hidGyotai")))
	xstrTenpo      = Trim(CStr(Request("hidTenpo")))
	xstrBumon      = Trim(CStr(Request("hidBumon")))
	
	'期間区分指定無しの場合は絞込みしない
	If (xstrKikanKbn = "") Then
		Exit Function
	End If
	'値指定かつ期間Fromが指定無しの場合は絞込みしない
	If (xstrKikanKbn = P_CON_SEARCH_KUBUN_ATAI) And (xstrKikanFrom = "9999/99/99") Then
		Exit Function
	End If
	'範囲指定かつ期間From、期間Toが指定無しの場合は絞込みしない
	If (xstrKikanKbn = P_CON_SEARCH_KUBUN_HANI) And (xstrKikanFrom = "9999/99/99") And (xstrKikanTo = "9999/99/99") Then
		Exit Function
	End If
	
	'SQL文を生成
	xSql = ""
	xSql = xSql & " AND EXISTS"
	xSql = xSql & "     (SELECT *"
	xSql = xSql & "        FROM S_仕入伝票HF WITH(NOLOCK)"
	xSql = xSql & "        LEFT JOIN"
	xSql = xSql & "             S_仕入伝票MF WITH(NOLOCK)"
	xSql = xSql & "          ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "         AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
	xSql = xSql & "       INNER JOIN"
	xSql = xSql & "             M_店舗 WITH(NOLOCK)"
	xSql = xSql & "          ON M_店舗.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "         AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD"
	xSql = xSql & "        LEFT JOIN"
	xSql = xSql & "             M_部門 WITH(NOLOCK)"
	xSql = xSql & "          ON M_部門.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "         AND M_部門.店舗CD = S_仕入伝票HF.店舗CD"
	xSql = xSql & "         AND M_部門.部門CD = S_仕入伝票HF.部門CD"
	xSql = xSql & "       WHERE S_仕入伝票HF.企業CD = M_業者企業食材.企業CD"
	If (xstrKikanKbn = P_CON_SEARCH_KUBUN_ATAI) Then
		xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 = '" & xstrKikanFrom & "'"
	Else
		If xstrKikanFrom <> "9999/99/99" Then
			xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 >= '" & xstrKikanFrom & "'"
		End If
		If xstrKikanTo <> "9999/99/99" Then
			xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 <= '" & xstrKikanTo & "'"
		End If
	End If
	If xstrChiku <> "" Then
		xSql = xSql & "         AND M_店舗.地区CD IN (" & xstrChiku & ")"
	End If
	If xstrGyotai <> "" Then
		xSql = xSql & "         AND M_店舗.業態CD IN (" & xstrGyotai & ")"
	End If
	If xstrTenpo <> "" Then
		xSql = xSql & "         AND M_店舗.店舗CD IN (" & xstrTenpo & ")"
	End If
	If xstrBumon <> "" Then
		xSql = xSql & "         AND Right(('0000' + Convert(Varchar, M_部門.部門CD)), 4) + M_部門.部門名称 IN ('" & Replace(xstrBumon, ",", "','") & "')"
	End If
	xSql = xSql & "         AND S_仕入伝票HF.仕入先CD   = " & vTableName & ".業者CD"
	xSql = xSql & "         AND S_仕入伝票MF.業者食材CD = " & vTableName & ".業者食材CD"
	xSql = xSql & "         AND S_仕入伝票MF.仕入数量 <> 0"
	xSql = xSql & "     ) "
	
	'SQL文を返却
	afGetSearchSql_ShiireJisseki = xSql
	
End Function
%>



<%
Function afGetSearchSql_ShohinName(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_ShohinName() 
'*  版数		: 001
'*  機能概要	: 商品名称の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_NONE
				xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
			Case Else
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
		End Select
		'マルチ検索用にスペースをカンマに置き換え
		vstrInputText = Replace(vstrInputText, "　", ",")
		vstrInputText = Replace(vstrInputText, " ", ",")
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_ShohinName = xSql
	
End Function
%>

<%
Function afGetSearchSql_Kikaku(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_Kikaku() 
'*  版数		: 001
'*  機能概要	: 規格の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_NONE
				xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_表示1.[一括表示：内容量]                Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
			Case Else
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_表示1.[一括表示：内容量]                Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
		End Select
		'複数検索用にスペースをカンマに置き換え
		vstrInputText = Replace(vstrInputText, "　", ",")
		vstrInputText = Replace(vstrInputText, " ", ",")
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_Kikaku = xSql
	
End Function
%>

<%
Function afGetSearchSql_MakerName(vstrSelectCsv)
'************************************************************************
'*  関数名		: afGetSearchSql_MakerName() 
'*  版数		: 001
'*  機能概要	: メーカー名の検索条件SQLを取得する
'*  引数		: vstrSelectCsv : 選択メーカー名のCSV
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrSelectCsv <> "" Then
		If UCase(Trim(CStr(SESSION("PROCID")))) = "FMF050" Then
			'商品情報照会画面の場合、完全一致
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] = '" & P_CON_SEARCH_REPLACE & "'"
			xSqlTemp = xSqlTemp & ")"
        Else
			'それ以外の場合、部分一致
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
			xSqlTemp = xSqlTemp & ")"
        End If
		xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_MakerName = xSql
	
End Function
%>

<%
Function afGetSearchSql_Jicfs(vstrSelectCsv)
'************************************************************************
'*  関数名		: afGetSearchSql_Jicfs() 
'*  版数		: 001
'*  機能概要	: JICFSの検索条件SQLを取得する
'*  引数		: vstrSelectCsv : 選択JICFSコードのCSV
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrSelectCsv <> "" Then
		xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）] Like '" & P_CON_SEARCH_REPLACE & "%'"
		xSqlTemp = xSqlTemp & ")"
		xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_Jicfs = xSql
	
End Function
%>

<%
Function afGetSearchSql_Allergen(vstrSearcKubun, vstrCheckedCsv, vstrChkContami)
'************************************************************************
'*  関数名		: afGetSearchSql_Allergen() 
'*  版数		: 001
'*  機能概要	: アレルゲンの検索条件SQLを取得する
'*  引数		: vstrSearcKubun : アレルゲン検索区分
'*				: vstrCheckedCsv : 非選択アレルゲン名のCSV
'*				: vstrChkContami : コンタミ検索チェック
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearchA
	Dim xSqlSearchB
	Dim xSqlSearchC
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearchA = ""
	xSqlSearchB = ""
	xSqlSearchC = ""
	If (vstrSearcKubun <> "") And (vstrCheckedCsv <> "") Then
		'★ 通常条件(アーモンド)
		xSqlTemp = ""
			
		If Instr(vstrCheckedCsv, "アーモンド") > 0 Then 
			vstrCheckedCsv = Replace(vstrCheckedCsv, "アーモンド", "")
			
			If vstrSearcKubun = "0" Then
				'アレルゲン検索条件が『未入力』の場合、Nullデータも含む
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '0'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] Is Null"
				xSqlTemp = xSqlTemp & ")"
			Else
				xSqlTemp = xSqlTemp & "( M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '" & vstrSearcKubun & "'"
				xSqlTemp = xSqlTemp & ")"
			End If
			
			If vstrSearcKubun = "2" Then
				xSqlSearchA = afGetMultiSerchSql("アーモンド", xSqlTemp, P_CON_SEARCH_KUBUN_AND)
			Else
				xSqlSearchA = afGetMultiSerchSql("アーモンド", xSqlTemp, P_CON_SEARCH_KUBUN_OR)
			End If
	        
		End If
				
		'★ 通常条件(アーモンド以外)
		xSqlTemp = ""
		
		If vstrSearcKubun = "0" Then
			'アレルゲン検索条件が『未入力』の場合、Nullデータも含む
			xSqlTemp = xSqlTemp & "(   M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '0'"
			xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] Is Null"
			xSqlTemp = xSqlTemp & ")"
        Else
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '" & vstrSearcKubun & "'"
			xSqlTemp = xSqlTemp & ")"
        End If
		If vstrSearcKubun = "2" Then
			xSqlSearchB = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_AND)
		Else
			xSqlSearchB = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		End If
		
		'★ コンタミ注意喚起条件
		xSqlTemp = ""
		If vstrChkContami = "ON" Then
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_品質詳細.製造工場のアレルゲンコンタミ注意喚起 Like '%" & P_CON_SEARCH_REPLACE & "%'"
			xSqlTemp = xSqlTemp & ")"
			xSqlSearchC = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		End If
		
		'SQL文を結合
		If (xSqlSearchA <> "") And (xSqlSearchB <> "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND (( " & xSqlSearchA & " ) OR ( " & xSqlSearchB & " ) OR ( " & xSqlSearchC & " )) "
			
		ElseIf (xSqlSearchA <> "") And (xSqlSearchB <> "") And (xSqlSearchC = "") Then
			xSql = xSql & " AND (( " & xSqlSearchA & " ) OR ( " & xSqlSearchB & " )) "
			
		ElseIf (xSqlSearchA <> "") And (xSqlSearchB = "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND (( " & xSqlSearchA & " ) OR ( " & xSqlSearchC & " )) "
			
		ElseIf (xSqlSearchA = "") And (xSqlSearchB <> "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND (( " & xSqlSearchB & " ) OR ( " & xSqlSearchC & " )) "
						
		ElseIf (xSqlSearchA <> "") And (xSqlSearchB = "") And (xSqlSearchC = "") Then
			xSql = xSql & " AND ( " & xSqlSearchA & " ) "
			
		ElseIf (xSqlSearchA = "") And (xSqlSearchB <> "") And (xSqlSearchC = "") Then
			xSql = xSql & " AND ( " & xSqlSearchB & " ) "
		
		ElseIf (xSqlSearchA = "") And (xSqlSearchB = "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND ( " & xSqlSearchC & " ) "
			
		End If
		
	End If
	
	'SQL文を返却
	afGetSearchSql_Allergen = xSql
	
End Function
%>

<%
Function afGetSearchSql_GensanCu(vstrSelCode, vstrInputText, vstrNoneCheck)
'************************************************************************
'*  関数名		: afGetSearchSql_GensanCu() 
'*  版数		: 001
'*  機能概要	: 原産国の検索条件SQLを取得する
'*  引数		: vstrSelCode   : 選択国コード
'*				: vstrInputText : あいまい検索テキスト入力
'*				: vstrNoneCheck : 含まないチェック
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSqlTemp
	Dim xItemName
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	'対象項目を設定
	xItemName = " M_FDB商品情報_表示1.原産国 "
	
	'SQL文を生成
	xSql = ""
	If (vstrSelCode <> "") Or (vstrInputText <> "") Then
		xSql = xSql &" AND ( "
		
		'★ 原産国選択による条件
		Select Case vstrSelCode
			Case ""
				'『全て』選択 → 条件無し
			Case "NULL"
				'『未入力』選択 → 原産国コード未入力データ
				xSql = xSql & " (   M_FDB商品情報_表示1.原産国コード = '' "
				xSql = xSql & "  OR M_FDB商品情報_表示1.原産国コード Is Null"
				xSql = xSql & " ) " 
			Case Else
				'選択している場合 → 選択国で絞り込み
				If vstrNoneCheck <> "ON" Then
					xSql = xSql & " M_FDB商品情報_表示1.原産国コード = '" & vstrSelCode & "'"
				Else
					'『含まない』にチェック有の場合、コード未入力のデータは含まない
					xSql = xSql & " (    M_FDB商品情報_表示1.原産国コード <> '" & vstrSelCode & "'"
					xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード <> ''"
					xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード Is Not Null"
					xSql = xSql & " ) "
				End If
		End Select
		
		'★ あいまい入力による条件
		If vstrInputText <> "" Then
			'原産国選択による条件との連結が必要な場合、ORを付加
			If vstrSelCode <> "" Then
				xSql = xSql & " OR ("
			Else
				xSql = xSql & " ( "
			End If
			
			'****** 検索SQL作成用の情報を取得 ******
			Dim xstrCountryCdCsv
			Dim xstrCountryWordCsv
			'検索対象となる国コード一覧を取得
			Erase xarrTempDataTbl
			xSqlTemp = ""
			xSqlTemp = xSqlTemp & "SELECT DISTINCT"
			xSqlTemp = xSqlTemp & "       国ｺｰﾄﾞ"
			xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
			xSqlTemp = xSqlTemp & " WHERE 検索ｷｰﾜｰﾄﾞ LIKE '%" & vstrInputText & "%'"
			xSqlTemp = xSqlTemp & " UNION "
			xSqlTemp = xSqlTemp & "SELECT M_FDBマスタコードリスト.コード値"
			xSqlTemp = xSqlTemp & "  FROM M_FDBマスタコードリスト"
			xSqlTemp = xSqlTemp & " INNER JOIN"
			xSqlTemp = xSqlTemp & "       M_FDBマスタ項目名管理 "
			xSqlTemp = xSqlTemp & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタ項目名管理.ﾏｽﾀ識別CD"
			xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタ項目名管理.項目連番"
			xSqlTemp = xSqlTemp & " WHERE M_FDBマスタ項目名管理.項目名 = '原産国コード' "
			xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.コード名称 LIKE '%" & vstrInputText & "%'"
			Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
				Case SQL_NG
					'エラー
					apintErrCd = 99
					Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf051")
					Exit Function
				Case SQL_DATA_NONE
					'データ無しの場合
					xstrCountryCdCsv = ""
				Case SQL_SUCCESS
					'国ｺｰﾄﾞのCsv文字列を作成
					xstrCountryCdCsv = ""
					For xIdx = 0 To xintTempDataCnt - 1
						If xstrCountryCdCsv <> "" Then
							xstrCountryCdCsv = xstrCountryCdCsv & ","
						End If
						xstrCountryCdCsv = xstrCountryCdCsv & xarrTempDataTbl(0, xIdx)
					Next
			End Select
			'検索対象となる国検索ｷｰﾜｰﾄﾞ一覧を取得
			If xstrCountryCdCsv <> "" Then
				Erase xarrTempDataTbl
				xSqlTemp = ""
				xSqlTemp = xSqlTemp & "SELECT DISTINCT"
				xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
				xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (" & xstrCountryCdCsv & ")"
				Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
					Case SQL_NG
						'エラー
						apintErrCd = 99
						Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf051")
						Exit Function
					Case SQL_DATA_NONE
						'データ無しの場合
						xstrCountryWordCsv = vstrInputText
					Case SQL_SUCCESS
						'国検索ｷｰﾜｰﾄﾞのCsv文字列を作成(もともと入力された文字列を含む)
						xstrCountryWordCsv = vstrInputText
						For xIdx = 0 To xintTempDataCnt - 1
							xstrCountryWordCsv = xstrCountryWordCsv & "," & xarrTempDataTbl(0, xIdx)
						Next
				End Select
			Else
				xstrCountryWordCsv = vstrInputText
			End If
			
			'****** 検索SQL作成 ******
			Dim vstrJoinWord	'条件連結子
			Dim vstrSqlLike		'Like条件文字列
			Dim vstrSqlIn		'In条件文字列
			If vstrNoneCheck <> "ON" Then
				'通常の場合
				vstrJoinWord = " OR "
				vstrSqlLike  = " Like "
				vstrSqlIn    = " In "
			Else
				'『含まない』にチェックがある場合
				vstrJoinWord = " AND "
				vstrSqlLike  = " Not Like "
				vstrSqlIn    = " Not In "
			End If
			'国ｺｰﾄﾞによる検索実行
			If xstrCountryCdCsv <> "" Then
				xSql = xSql & " M_FDB商品情報_表示1.原産国ｺｰﾄﾞ " & vstrSqlIn & " (" & xstrCountryCdCsv & ") "
			End If
			'検索ｷｰﾜｰﾄﾞによる検索実行
			If xstrCountryWordCsv <> "" Then
				'国ｺｰﾄﾞによる検索と連結が必要な場合、条件連結子を付加
				If xstrCountryCdCsv <> "" Then
					xSql = xSql & vstrJoinWord
				End If
				'検索ｷｰﾜｰﾄﾞCSVを配列化し、順次条件として設定
				Dim xarrCountryWord
				xarrCountryWord = Split(xstrCountryWordCsv, ",")
				'▽▽▽ 検索ｷｰﾜｰﾄﾞの分だけループ ▽▽▽
				For xIdx = 0 To UBound(xarrCountryWord)
					If xIdx <> 0 Then
						xSql = xSql & vstrJoinWord
					End If
					xSql = xSql & xItemName & vstrSqlLike & " '%" & xarrCountryWord(xIdx) & "%' "
				Next
				'△△△ ループここまで △△△
			End If
			xSql = xSql & " ) "
		End If
		xSql = xSql &" ) "
    End If
	
	'SQL文を返却
	afGetSearchSql_GensanCu = xSql
	
End Function
%>

<%
Function afGetSearchSql_Genzairyo(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_Genzairyo() 
'*  版数		: 001
'*  機能概要	: 原材料の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_NONE
				xSqlTemp = xSqlTemp & "(    M_FDB商品情報_品質詳細.[原材料(個別)]   Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_表示1.[一括表示:原材料名] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
			Case Else
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_品質詳細.[原材料(個別)]   Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_表示1.[一括表示:原材料名] Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
		End Select
		'複数検索用にスペースをカンマに置き換え
		vstrInputText = Replace(vstrInputText, "　", ",")
		vstrInputText = Replace(vstrInputText, " ", ",")
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
	End If
	
	'SQL文を返却
	afGetSearchSql_Genzairyo = xSql
	
End Function
%>

<%
Function afGetSearchSql_GenzairyoGensanCu(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_GenzairyoGensanCu() 
'*  版数		: 001
'*  機能概要	: 原材料原産地の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSqlTemp
	Dim xItemName
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	'検索対象項目を設定
	xItemName = " (M_FDB商品情報_表示2.産地表示対象原材料の産地 + ' ' + M_FDB商品情報_表示1.[一括表示:原料原産地名]) "
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	If vstrInputText <> "" Then
		'入力原材料文字列をスペースを区切りとして配列化
		Dim xarrMaterialCountry
		Dim xblnOutputFlg_MaterialCountry
		vstrInputText = Replace(vstrInputText," ", ",")		'半角スペース → 『,』
		vstrInputText = Replace(vstrInputText,"　", ",")		'全角スペース → 『,』
		xarrMaterialCountry = Split(vstrInputText, ",")
		'検索SQL作成用に検索ｷｰﾜｰﾄﾞを取得
		Erase xarrTempDataTbl
		xSqlTemp = ""
		xblnOutputFlg_MaterialCountry = False
		For xIdx = 0 To UBound(xarrMaterialCountry)
			If xarrMaterialCountry(xIdx) <> "" Then
				If xblnOutputFlg_MaterialCountry Then
					xSqlTemp = xSqlTemp & " UNION "
				End If
				xSqlTemp = xSqlTemp & "SELECT DISTINCT"
				xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
				xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (SELECT 国ｺｰﾄﾞ"
				xSqlTemp = xSqlTemp & "                    FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & "                   WHERE 検索ｷｰﾜｰﾄﾞ Like '%" & xarrMaterialCountry(xIdx) & "%')"
				xblnOutputFlg_MaterialCountry = True
			End If
		Next
		Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG			'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf051")
				Exit Function
			Case SQL_DATA_NONE	'データ無し
			Case SQL_SUCCESS	'成功
				'入力原材料文字列の配列に取得検索ｷｰﾜｰﾄﾞを付加する
				For xIdx = 0 To xintTempDataCnt - 1
					Redim Preserve xarrMaterialCountry(UBound(xarrMaterialCountry) + 1)
					xarrMaterialCountry(UBound(xarrMaterialCountry)) = xarrTempDataTbl(0, xIdx)
				Next
		End Select
		'検索SQL作成準備
		Dim xstrJoinWord
		If vstrSearchKubun = P_CON_SEARCH_KUBUN_OR Then
			'『OR』の場合
			xstrJoinWord = " OR "
		Else
			'『AND』、『含まない』の場合
			xstrJoinWord = " AND "
		End If
		xblnOutputFlg_MaterialCountry = False
		'検索SQL作成
		xSql = xSql & " AND ( "
		For xIdx = 0 To UBound(xarrMaterialCountry)
			If Trim(xarrMaterialCountry(xIdx)) <> "" Then
				'2つめ以降の条件の場合、条件連結
				If xblnOutputFlg_MaterialCountry Then
					xSql = xSql &  xstrJoinWord
				End If
				'検索条件記入
				If vstrSearchKubun <> P_CON_SEARCH_KUBUN_NONE Then
					xSql = xSql & xItemName &  " Like '%" & xarrMaterialCountry(xIdx) & "%'"
				Else
					'『含まない』の場合、Not Likeで検索
					xSql = xSql & xItemName & " Not Like '%" & xarrMaterialCountry(xIdx) & "%'"
				End If
				xblnOutputFlg_MaterialCountry = True
			End If
		Next
		xSql = xSql & " ) "
	End If
	
	'SQL文を返却
	afGetSearchSql_GenzairyoGensanCu = xSql
	
End Function
%>

<%
Function afGetSearchSql_Shgenryo(vstrSelShgenryo)
'************************************************************************
'*  関数名		: afGetSearchSql_Shgenryo() 
'*  版数		: 001
'*  機能概要	: 主原料の検索条件SQLを取得する
'*  引数		: vstrSelShgenryo : 主原料
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrSelShgenryo <> "" Then
		xSql = xSql & " AND ( "
		If vstrSelShgenryo = "null" Then
		    xSql = xSql & "    M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 Is Null "
		    xSql = xSql & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = ''"
        Else
		    xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = '" & vstrSelShgenryo & "'"
	    End If
	    xSql = xSql & " ) "
	End If
	
	'SQL文を返却
	afGetSearchSql_Shgenryo = xSql
	
End Function
%>

<%
Function afGetSearchSql_LastUpdateDate(vstrTxtLastUpdateYear, vstrSelLastUpdateMonth, vstrSelLastUpdateDay)
'************************************************************************
'*  関数名		: afGetSearchSql_LastUpdateDate() 
'*  版数		: 001
'*  機能概要	: 最終更新日付の検索条件SQLを取得する
'*  引数		: vstrTxtLastUpdateYear  : 最終更新年
'*				: vstrSelLastUpdateMonth : 最終更新月
'*				: vstrSelLastUpdateDay   : 採取更新日
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If IsDate(vstrTxtLastUpdateYear & "/" & vstrSelLastUpdateMonth & "/" & vstrSelLastUpdateDay) Then
		xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
		xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
		xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
		xSql = xSql & "                    ELSE '9999/99/99'"
		xSql = xSql & "                END "
		xSql = xSql & "      END >= '" & Format(vstrTxtLastUpdateYear & "/" & vstrSelLastUpdateMonth & "/" & vstrSelLastUpdateDay, "yyyy/mm/dd") & "'"
	End If
	
	'SQL文を返却
	afGetSearchSql_LastUpdateDate = xSql
	
End Function
%>

<%
Function afGetSearchSql_MustItem(vstrSysDate, vstrChkMustItemInputed, vstrChkMustItemUnInputed)
'************************************************************************
'*  関数名		: afGetSearchSql_MustItem() 
'*  版数		: 001
'*  機能概要	: 必須項目絞込の検索条件SQLを取得する
'*  引数		: vstrSysDate   : 必須項目ワークの作成日時
'*				: vstrChkMustItemInputed   : 全て入力済みのチェック
'*				: vstrChkMustItemUnInputed : 一部未入力のチェック
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintMustItemCnt
	Dim xarrMustItemTbl()
	
	'SQL文を生成
	xSql = ""
	If ((vstrChkMustItemInputed = "ON" And vstrChkMustItemUnInputed <> "ON") _
			Or (vstrChkMustItemInputed <> "ON" And vstrChkMustItemUnInputed = "ON")) Then
		'『全て入力済み』、『一部未入力』のどちらか一方にチェックがある場合のみ
		
		'必須項目一覧を取得
		xintMustItemCnt = 0
		If Not afGetMustItemList(vstrSysDate, xintMustItemCnt, xarrMustItemTbl) Then
			afGetSearchSql_MustItem = ""
			Exit Function
		End If
		
		If xintMustItemCnt > 0 Then
			'必須項目設定が存在する場合
			xSql = xSql & " AND ( "
			For xIdx = 0 To xintMustItemCnt - 1
				Dim xstrItemName
				xstrItemName = xarrMustItemTbl(0,xIdx)
				If vstrChkMustItemInputed = "ON" Then
					'『全て入力済み』の場合
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & " ( "
					xSql = xSql &  xstrItemName & " Is Not Null "
					If Trim(CStr(xarrMustItemTbl(4, xIdx))) <> "" Then
						'未入力値の設定がある場合、その値でチェックを行う
						xSql = xSql & " AND "
						xSql = xSql &  xstrItemName & " <> " & xarrMustItemTbl(4, xIdx)
					End If
					If Trim(CStr(xarrMustItemTbl(3,xIdx))) = "1" Then
						'文字型の場合、空文字もチェック
						xSql = xSql & " AND "
						xSql = xSql &  xstrItemName & " <> '' "
					End If
					xSql = xSql & " ) "
				Else
					'『一部未入力』の場合
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & " ( "
					xSql = xSql &  xstrItemName & " Is Null "
					If Trim(CStr(xarrMustItemTbl(4, xIdx))) <> "" Then
						'未入力値の設定がある場合、その値でチェックを行う
						xSql = xSql & " OR "
						xSql = xSql &  xstrItemName & " = " & xarrMustItemTbl(4, xIdx)
					End If
					If Trim(CStr(xarrMustItemTbl(3, xIdx))) = "1" Then
						'文字型の場合、空文字もチェック
						xSql = xSql & " OR "
						xSql = xSql &  xstrItemName & " = '' "
					End If
					xSql = xSql & " ) "
				End If
			Next
			xSql = xSql & " ) "
		Else
			'必須項目設定が存在しないかつ『一部未入力』にチェックがある場合、抽出を行わない
			xSql = xSql & " AND 1 = 0"
		End If
	End If
	
	'SQL文を返却
	afGetSearchSql_MustItem = xSql
	
End Function
%>

<%
Function afGetSearchSql_PbNb(vstrRdoPBNB)
'************************************************************************
'*  関数名		: afGetSearchSql_PbNb() 
'*  版数		: 001
'*  機能概要	: PB/NB分類の検索条件SQLを取得する
'*  引数		: vstrRdoPBNB : PB/NB分類
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文の生成
	xSql = ""
	If vstrRdoPBNB <> "" And vstrRdoPBNB <> "9" Then
		'PB/NB分類が指定された場合のみ
		xSql = xSql & " AND M_FDB商品情報_商品基本他.[PB/NB分類ｺｰﾄﾞ] = '" & vstrRdoPBNB & "'"
	End If
	
	'SQL文の返却
	afGetSearchSql_PbNb = xSql
	
End Function
%>

<%
Function afGetMultiSerchSql(vstrInputString, vstrSourceSql, vstrSearchKubun)
'************************************************************************
'*  関数名　　: afGetMultiSerchSql() 
'*  版数　　　: 001
'*  機能概要　: 複数単語指定の検索条件SQL文の生成を行う
'*  引数　　　: vstrInputString : 画面の入力文字列(カンマ区切りで複数選択)
'*      　　　: vstrSourceSql   : 元となる検索条件SQL文(検索条件置換文字列を含む)
'*      　　　: vstrSearchKubun : 検索区分(0:AND, 1:OR, 2:含まない)
'*  戻り値　　: 検索条件SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSqlReturn
	Dim xSearchTxt 
	
	afGetMultiSerchSql = ""
	
	'未入力チェック
	vstrInputString = Trim(CStr(vstrInputString))
	If vstrInputString = "" Then
		Exit Function
	End If
	
	'複数入力検索条件を指定方法で連結
	xSqlReturn = ""
	For xIdx = 0 To UBound(Split(vstrInputString, ","))
		xSearchTxt = Trim(Split(vstrInputString, ",")(xIdx))
		If xSearchTxt <> "" Then
			If xSqlReturn <> "" Then
				If vstrSearchKubun = P_CON_SEARCH_KUBUN_OR Then
					xSqlReturn = xSqlReturn & " OR "
				Else
					xSqlReturn = xSqlReturn & " AND "
				End If
			End If
			xSqlReturn = xSqlReturn & Replace(vstrSourceSql, P_CON_SEARCH_REPLACE, xSearchTxt)
		End If
	Next
	
	'作成した文字列の返却
	afGetMultiSerchSql = xSqlReturn
	
End Function
%>

<%
Function afInsertSearchWkData_Food(vintMode, vstrKigyoCd, vstrSysDate)
'************************************************************************
'*  関数名      : afInsertSearchWkData_Food() 
'*  機能概要    : 商品情報と関連付いていない食材データを登録する
'*  引数        : vintMode       : 処理モード
'*              : vstrKigyoCd    : 企業CD
'*              : vstrSysDate    : ワーク作成システム日付
'*  戻り値      : True:処理成功 False:処理失敗
'*  備考        : 
'*  更新履歴    : Reb 14.7.10 新規作成 by 土井
'*              : Rev 20.11.16 仕入実績による抽出条件を追加 by 鈴木
'************************************************************************
	Dim xSql

	afInsertSearchWkData_Food = False
	
	'----------------------------------------------
	' SQLを作成
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = xSql & "INSERT INTO WM_FDB商品情報 ("
    	xSql = xSql & "       SESSIONID"
    	xSql = xSql & "     , 作成日時"
    	xSql = xSql & "     , 業者食材CD"
    	xSql = xSql & "     , 業者食材名称"
    	xSql = xSql & "     , 業者CD"
    	xSql = xSql & "     , 業者名称"
    	xSql = xSql & "     , 商品情報業者CD"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカープライベートコード"
	xSql = xSql & "     , 共通商品コード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , 商品名"
	xSql = xSql & "     , JICFS名称"
	xSql = xSql & "     , 希望小売価格"
	xSql = xSql & "     , 内容量"
	xSql = xSql & "     , 内容量単位 "
	xSql = xSql & "     , 発売日"
	xSql = xSql & "     , 最新更新日付"
	xSql = xSql & "     , FDBFLG"
	xSql = xSql & "     , 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 企業登録ﾌﾗｸﾞ"
	xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ ) "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       TOP " & (CInt(FDB_SEARCH_MAX) + 1) '←最大値以上は登録しても表示しないから意味無い
	xSql = xSql & "       '" & SESSION.SessionID & "'"
	xSql = xSql & "     , '" & vstrSysDate & "'"
	xSql = xSql & "     , M_業者企業食材.業者食材CD AS 業者食材CD"
    	xSql = xSql & "     , M_業者企業食材.業者食材名称 AS 業者食材名称"
    	xSql = xSql & "     , M_業者企業食材.業者CD AS 業者CD"
    	xSql = xSql & "     , M_企業仕入先.仕入先略称 AS 業者名称"
    	xSql = xSql & "     , 0 AS 商品情報業者CD"
    	xSql = xSql & "     , '' AS メーカーコード"
    	xSql = xSql & "     , '' AS メーカープライベートコード"
    	xSql = xSql & "     , M_企業食材.企業食材CD AS 共通商品コード"
    	xSql = xSql & "     , '" & Session("Wk_ComName") & "' AS メーカー名"
    	xSql = xSql & "     , M_企業食材.企業食材名称 AS 商品名"
    	xSql = xSql & "     , '' AS JICFS名称"
    	xSql = xSql & "     , 0 AS 希望小売価格"
    	xSql = xSql & "     , '' AS 内容量"
    	xSql = xSql & "     , '' AS 内容量単位"
    	xSql = xSql & "     , '' AS 発売日"
    	xSql = xSql & "     , '' AS 最新更新日付"
    	xSql = xSql & "     , 0 AS FDBFLG"
    	xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙ業者CD"
    	xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    	xSql = xSql & "     , 3 AS 企業登録ﾌﾗｸﾞ"
    	xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    	xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    	'商品管理対象区分=0 かつ 商品情報と関連付いていない食材を抽出
    	xSql = xSql & "  FROM M_業者企業食材 WITH(NOLOCK)"
    	xSql = xSql & " INNER JOIN M_企業食材"
    	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    	xSql = xSql & "  LEFT JOIN M_企業仕入先"
    	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
    	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    	xSql = xSql & " WHERE M_業者企業食材.企業CD = " & vstrKigyoCd
    	xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
    	'商品情報と関連付いていない食材
    	xSql = xSql & " AND NOT EXISTS ("
    	xSql = xSql & " SELECT * FROM M_FDB商品関連 WHERE 業者CD=M_業者企業食材.業者CD AND (企業CD=0 OR 企業CD=M_業者企業食材.企業CD) AND 業者食材CD=M_業者企業食材.業者食材CD"
    	xSql = xSql & " )"
    	xSql = xSql & " AND NOT EXISTS ("
    	xSql = xSql & " SELECT * FROM M_FDB商品関連_企業 WHERE 業者CD=M_業者企業食材.業者CD AND 企業CD=M_企業食材.企業CD AND 業者食材CD=M_業者企業食材.業者食材CD"
    	xSql = xSql & " )"
	'仕入先名称
	If (Trim(CStr(Request("selSiire"))) <> "NOSELECT") And (Trim(CStr(Request("selSiire"))) <> "") Then
	    xSql = xSql & " AND M_業者企業食材.業者CD = " & Trim(Request("selSiire"))
	End If
	'大分類
	If (Trim(Request("selMacroTax")) <> "") And (Trim(Request("selMacroTax")) <> "NOSELECT") Then
	    xSql = xSql & " AND M_企業食材.大分類CD = " & Trim(Request("selMacroTax"))
	End If
	'企業食材コード - From
	If Trim(Request("txtKFoodCDFr")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(Request("txtKFoodCDFr")) & "'"
	End If
	'企業食材コード - To
	If Trim(Request("txtKFoodCDTo")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(Request("txtKFoodCDTo")) & "'"
	End If
    '企業食材名称
    If Trim(CStr(Request("txtKFoodName"))) <> "" Then
		xSql = xSql & "   AND (M_企業食材.企業食材名称 LIKE '%" & Trim(CStr(Request("txtKFoodName"))) & "%'"
        xSql = xSql & "    OR  M_企業食材.企業食材ｶﾅ名称 LIKE '%" & Trim(CStr(Request("txtKFoodName"))) & "%')"
    End If
	'取扱食材基準日
	If IsDate(Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day"))) Then
		xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
        xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Trim(Request("K_KijunDay_Year")) & "/" & Trim(Request("K_KijunDay_Month")) & "/" & Trim(Request("K_KijunDay_Day")) & "'"
	End If
	'仕入実績
	xSql = xSql & afGetSearchSql_ShiireJisseki("M_業者企業食材")
	
	'----------------------------------------------
	'　SQL実行
	'----------------------------------------------
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertSearchWkData_Food(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf051")
		Exit Function
	End If
	
	'正常終了
	afInsertSearchWkData_Food = True
End Function
%>

