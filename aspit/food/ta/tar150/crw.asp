<!-- crw.asp -->
<%
Response.Buffer = TRUE
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        : 
'*  更新履歴    : Rev 11.7.14  新規作成 by 池松
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 13.6.4  「客単価」「金額」「金額構成比」追加 by 佐藤
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え、およびエラーメッセージ対応 by 吉村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<%
'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrKigyoCd				'企業CD
Dim apstrTenpoCd				'店舗CD
Dim apstrSvrUserId              'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apstrKigyoKbn				'企業区分
Dim apstrPGID					'ﾌﾟﾛｸﾞﾗﾑID
Dim apintTenpoKbn				'店舗区分(1:本部/0:店舗)
Dim apintFcKbn					'FC区分
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日付

'企業マスタ設定値
Dim apstrKigyoData()            'M_企業より取得したﾃﾞｰﾀ配列
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apstrHeader					'対象日ﾍｯﾀﾞ文言
Dim apstrMeisaiHeader			'対象日ﾍｯﾀﾞ文言(明細表示用)

'総合計出力判定
Dim apGokeiFlg					'総合計出力フラグ
Dim apstrDateFF					'判定用日付(FROM)
Dim apstrDateTT					'判定用日付(TO)

'画面明細出力用
Dim apHeaderDispFlg             '明細表示時、検索情報を出力するか否か
Dim apstrDispKigyoNm            '企業名(ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ時のみ)
Dim apstrMeisaiData()           '明細表示用ﾃﾞｰﾀ
Dim apstrSelTenpoData()         '明細ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ

'検索条件
Dim apintJyoken					'検索条件(年度/月度/日)
Dim apintKikan                  '検索条件(単日/範囲)
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apintsort					'ｿｰﾄ順
Dim apintSyuturyoku             '出力内容
Dim apstrSelTenpo				'店舗選択値(ﾏﾙﾁｾﾚｸﾄ)
Dim apstrSelKigyo				'企業選択値(ﾏﾙﾁｾﾚｸﾄ)

'明細出力用検索条件
Dim apstrSelectTenpoCd          '明細抽出条件(企業CD+店舗CD=13桁)
Dim apMeisaiKigyoCd				'企業CD(引数)
Dim apMeisaiTenpoCd				'店舗CD(引数)
Dim apstrKiten					'基点日
Dim apintWkCreate				'Wk作成ﾌﾗｸﾞ
Dim apstrSelectSysDate			'Wk作成日
Dim apintAddJyoken              '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】

'判定用フラグ
Dim apintEditFlg				'検索結果表示方法
Dim apDataFlg					'INSERTﾃﾞｰﾀ件数判定ﾌﾗｸﾞ

'総合計選択時、ﾁｪｯｸｴﾗｰ判定用
Dim apintErrorCd

Dim apstrLinkURL                '入力系ﾘﾝｸ表示制御ﾌﾗｸﾞ


'************************************************************************
' ■定数定義
'************************************************************************
Const P_CON_HYOJI_KENSAKU = "1"	'検索結果表示：明細(画面上)
Const P_CON_HYOJI_PREVIEW = "2"	'検索結果表示：プレビュー
Const P_CON_HYOJI_GRAPH   = "3"	'検索結果表示：グラフ
Const P_CON_THISYEAR      = 0   '今年のﾃﾞｰﾀ(ｸﾞﾗﾌ出力時)
Const P_CON_LASTYEAR      = 1	'昨年のﾃﾞｰﾀ(ｸﾞﾗﾌ出力時)
Const P_CON_TOTALSUM_CD = "9999999999999" '総合計時の企業CD+店舗CD

'リンク先の定義
Const P_CON_PAGE_TAF100       = "../taf100/default.asp"  '売上入力
Const P_CON_PAGE_TITLE_TAF100 = "売上入力"
Const P_CON_PAGE_TAF140       = "../taf140/default.asp"  '売上客層別入力
Const P_CON_PAGE_TITLE_TAF140 = "売上客層別入力"

'明細取得カラム数
Const P_CON_COL_HEADERSTR      = 7  '対象日文言
Const P_CON_COL_KYAKUSO_CD     = 9  '客層CD
Const P_CON_COL_KYAKUSO_NM     = 10 '客層名
Const P_CON_COL_KUMISU         = 11 '組数
Const P_CON_COL_KUMI_KOUSEIHI  = 12 '組数構成比
Const P_CON_COL_KYAKUSU        = 13 '客数
Const P_CON_COL_KYAKU_KOUSEIHI = 14 '客数構成比

'2013/06/04 add -------------------------------
Const P_CON_COL_KYAKUTANKA = 17		'客単価
Const P_CON_COL_KINGAKU = 18		'金額
Const P_CON_COL_KINGAKU_KOUSEIHI = 19 '金額構成比
'2013/06/04 add -------------------------------


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain
	
	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.14  新規作成 by 池松
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え by 吉村
'************************************************************************
Dim xIdx

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'■変数値取得■
	apstrSessionID = Session.SessionID				'SESSIONID
	apstrSysDate    = cfSetDatetime()				'システム日付

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))	   '店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))	   '企業区分
	apstrPGID           = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	apintFcKbn			= CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSvrUserId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apintTenpoKbn       = 1									   '店舗区分【1:本部/0:店舗】
    agstrLogName        = apstrPGID
    agblnDebugMode      = False
	If apstrKigyoKbn = "4" Then
		'Wk_ComType = "4" 時は店舗
		apintTenpoKbn       = 0
	End If

	'----------------------------------------------
	'　引継ぎ項目値の取得
	'----------------------------------------------
	apintJyoken     = Request("rdoJyoken")			'検索条件【1:年/2:月/3:日】
	apintKikan      = Request("rdoKikan")			'検索条件【1:単日/2:範囲】
	apintSort		= Request("rdoSort")			'ｿｰﾄ順
	apintSyuturyoku = Request("rdoShuturyoku")      '出力区分
	apstrSelKigyo	= Request("selKigyoList")		'引継選択企業CD
	apstrSelTenpo	= Request("selTenpoList")		'引継選択店舗CD
	
	If apstrSelTenpo = "0" or apintTenpoKbn = 0 Then
		'店舗未選択時は、基点日を条件に追加しない
		apstrKiten = ""
	Else
		'店舗未選択時は、基点日を条件に追加
		apstrKiten = Request("kitenbi")             '基点日
	End If
	
	apintAddJyoken = Request("addJyokenTenpo")      '検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintWkCreate = Request("wkCreateFlg")          'Wk作成ﾌﾗｸﾞ【1:Wk作成する/0：Wk作成しない】
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付
	If CStr(apstrSelectSysDate) = "" Then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSysDate
	End If
	
	apMeisaiKigyoCd = Request("searchKigyoCd")      '明細検索条件(企業CD)
	apMeisaiTenpoCd = Request("searchTenpoCd")      '明細検索条件(店舗CD)
	'明細検索条件(明細ｾﾚｸﾄﾎﾞｯｸｽvalue値)
	If apMeisaiKigyoCd <> "" and apMeisaiTenpoCd <> "" Then
		apstrSelectTenpoCd = cstr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     cstr(Right("00000" & apMeisaiTenpoCd, 5))
	Else
		apstrSelectTenpoCd = ""
	End If
	
	apintEditFlg    = Request("dispMode")	        '検索結果表示方法
	apHeaderDispFlg = False							'検索条件部非表示	
	
	'総合計対応
	'総合計のみ の場合は、帳票出力時も抽出条件を追加
	If CInt(apintSyuturyoku) = 1 Then
		apintAddJyoken = 1
		apMeisaiKigyoCd = "99999999"
		apMeisaiTenpoCd = "99999"
		apstrSelectTenpoCd = cstr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     cstr(Right("00000" & apMeisaiTenpoCd, 5))
	End If
	
	'ｴﾗｰｺｰﾄﾞ初期化
	If Request("totalDataChkError") = "" Then
		apintErrorCd = 0
	Else
		apintErrorCd = CInt(Request("totalDataChkError"))
	End If
	
	apstrMeisaiHeader = ""

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If		
			
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	
	'合計ﾌﾗｸﾞ初期化
	If CInt(apintSyuturyoku) = 0 Then
		'出力内容=「店舗明細」時は合計出力なし
		apGokeiFlg = False
	Else
		apGokeiFlg = True
	End If
	
	'INSERTデータ存在判定フラグ
	If CInt(apintWkCreate) = 1 Then
		apDataFlg = False
	Else
		'wk未作成時は、Requestパラメータより判定
		If request("wkDataExist") = "1" Then
			apDataFlg = True
		Else
			apDataFlg = False
		End If
	End If	
	
	'企業マスタ設定取得
	If (afGetKigyoMData = False) Then
		Exit Sub
	End If
	
	'以下、企業分ループして処理を行う
	For xIdx = 0 To Ubound(apstrKigyoData, 2)
		'決算日・決算月・年度フラグ・月度フラグを設定
		apstrKessanM =  Right("00" & apstrKigyoData(0,xIdx),2)	'決算月
		apstrKessanD =  Right("00" & apstrKigyoData(1,xIdx),2)  '決算日
		apintNendoFlg  = apstrKigyoData(2,xIdx)                 '年度フラグ
		apintGetudoFlg = apstrKigyoData(3,xIdx)                 '月度フラグ
		apstrSelKigyo = apstrKigyoData(4,xIdx)					'処理対象企業CD
		
		'日付取得、ﾚﾎﾟｰﾄﾍｯﾀﾞ文言作成
		If (afGetHiduke=False) Then
			Exit Sub
		End If
		
		'明細表示用対象日付の保存
		If apstrMeisaiHeader = "" Then
			apstrMeisaiHeader = apstrHeader
		End If
		
		'ｻﾞｰ・SVRの場合、自企業と同じ企業日付を設定(存在すれば)
		If CInt(apintFcKbn) = 2 or CInt(apintFcKbn) = 3 Then
			If CStr(apstrSelKigyoCd) = CStr(apstrKigyoCd) Then
				apstrMeisaiHeader = apstrHeader
			End If
		End If
		
		'企業が特定されている場合は、その企業の対象日
		If apMeisaiKigyoCd <> "" and CStr(apMeisaiKigyoCd) = CStr(Right("00000000" & apstrSelKigyoCd, 8)) Then
			apstrMeisaiHeader = apstrHeader
		End If
		
		'Wk作成ﾌﾗｸﾞが1の場合、Wkの作成処理
		If CInt(apintWkCreate) = 1 Then
			'総合計出力指定時に対象期間範囲が異なる場合、エラー。
			If CInt(apintSyuturyoku) <> 0 and apGokeiFlg = False Then
				apintErrorCd = 3
			End If
		
			'出力状態によって場合わけ
			If apintEditFlg = P_CON_HYOJI_KENSAKU or apintEditFlg = P_CON_HYOJI_PREVIEW Then
				'検索実行押下またはﾌﾟﾚﾋﾞｭｰ押下時、SVA_客層別売上2にWkデータを作成
				If afOpenRpt = False Then
					Exit Sub
				End If 
			End If
		End If
	Next
	
	'総合計出力判定(総合計のみ 選択時)
	'総合計出力NGの場合、ｴﾗｰﾒｯｾｰｼﾞを出して終了
	If CInt(apintSyuturyoku) = 1 and apintErrorCd <> 0 Then
		Call asErrorHTML(apintErrorCd)
		Exit Sub
	End If
	
	'グラフは客層で集約して出力
	If apintEditFlg = P_CON_HYOJI_GRAPH Then
		'SVA_G客層別売上にWkデータを作成
		If afInsertWkData_Graph = False Then
			Exit Sub
		End If
	End If	
	
	'Wk作成対象0件の場合は、データなしエラー(検索実行時以外)
	If apDataFlg = False and apintEditFlg <> P_CON_HYOJI_KENSAKU Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Sub
	End If
	
	'ﾌﾟﾚﾋﾞｭー、検索実行押下時は、Wk作成後に総合計を作成
	'対象期間ﾁｪｯｸｴﾗｰ発生時は除く
	If CInt(apintWkCreate) = 1 Then
		If apGokeiFlg = True  and _
		   (apintEditFlg = P_CON_HYOJI_KENSAKU or apintEditFlg = P_CON_HYOJI_PREVIEW) Then
			If afInsertTotalData() = False Then
				Exit Sub
			End If
		End If
	End If
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	Select Case apintEditFlg
	Case P_CON_HYOJI_KENSAKU	'検索実行
		'検索部店舗セレクトボックス内容取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If
		
		'ﾘﾝｸ遷移先URL取得処理
		Call asSetLinkURL()
		
		'検索条件部表示ﾌﾗｸﾞON(総合計のみ以外の場合)
		'If CInt(apintSyuturyoku) <> 1 Then
		'	apHeaderDispFlg =True
		'End If
		
		'1件でもINSERT対象がある場合、赤枠を表示する(総合計のみ以外)
		If CInt(apintSyuturyoku) <> 1 Then
			If Not(apDataFlg) Then
				apHeaderDispFlg = False
			Else
				apHeaderDispFlg = True
			End If
				
			'本部・店舗ログイン時、入力系リンクがある場合はデータ無しでも赤枠表示
			If CInt(apintFcKbn) = 0 Then
				'リンク表示対象外の場合、検索部を表示しない(総合計選択時除く)
				If apstrLinkURL <> "" or apstrSelectTenpoCd = P_CON_TOTALSUM_CD Then
					apHeaderDispFlg = True
				End If
			End If
		End If
		
		
		If (afGetKensakuData = False) Then
			Exit Sub
		End If
	Case P_CON_HYOJI_PREVIEW    'ﾌﾟﾚﾋﾞｭｰ
		If (afReportHTML = False) Then
			Exit Sub
		End If
	
	Case P_CON_HYOJI_GRAPH      'ｸﾞﾗﾌ出力
		If (afGraphHTML = False) Then
			Exit Sub
		End If
	End Select
	
End Sub
%>

<%
Function afGetKigyoMData()
'************************************************************************
'*  関数名　　: Function afGetKigyoMData() 
'*  機能概要　: 企業マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xintKensu	'件数
	Dim xstrData()	'決算ﾃﾞｰﾀ
	Dim xKigyoCd    '抽出対象企業CD
	
	afGetKigyoMData = False
	
	'抽出企業CD設定
	If CInt(apintWkCreate) = 1 Then
		'wk作成時は、引数で渡される選択企業CD
		xKigyoCd = apstrSelKigyo
	Else
		'wk未作成時
		'総合計時はﾛｸﾞｲﾝ企業CD(検索情報の作成用)
		IF apMeisaiKigyoCd = "99999999" Then
			xKigyoCd = "0"
		Else
			xKigyoCd = apMeisaiKigyoCd
		End If
		
	End If
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.企業CD "
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞り込みSQL
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "ON "
	xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " GROUP BY M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ, M_企業.企業CD " 
	xSql = xSql & " ORDER BY M_企業.企業CD"
	Select Case cfMkArraySearchData(xSql,xintKensu,apstrKigyoData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoMData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'正常終了
	afGetKigyoMData = True
	
End Function
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************
	Dim xYearF		'引数- 年(FROM)
	Dim xMonthF		'引数- 月(FROM)
	Dim xDateF		'引数- 日(FROM)
	Dim xYearT		'引数- 年(TO)
	Dim xMonthT		'引数- 月(TO)
	Dim xDateT		'引数- 日(TO)
	Dim xDateFF		'対象期間(FROM) 開始日
	Dim xDateTF		'対象期間(FROM) 終了日
	Dim xDateFT		'対象期間(TO) 開始日
	Dim xDateTT		'対象期間(TO) 終了日
	
	'初期値設定
	afGetHiduke = False
	apstrHeader = ""
	
	'引数より入力対象期間(年月日)を取得
	xYearF  = Request("selFromYear")
	xMonthF = right("00" & Request("selFromMonth"),2)
	xDateF  = right("00" & Request("selFromDay"),2)
	xYearT  = Request("selToYear")
	xMonthT = right("00" & Request("selToMonth"),2)
	xDateT  = right("00" & Request("selToDay"),2)

	Select Case apintJyoken
	'年度指定
	Case "1"
	'①明細対象期間FROM
	apstrDateF = xYearF  '対象期間FROM
	Call csChangeNendo(apstrDateF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFF,xDateTF)
	
	'②明細対象期間TO -> "範囲"の場合のみ
	If CInt(apintKikan) = 2 then
		apstrDateT = xYearT  '対象期間TO
		Call csChangeNendo(apstrDateT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFT,xDateTT)
	Else
		'対象期間(単日)
		apstrDateT = apstrDateF
		xDateFT = xDateFF
		xDateTT = xDateTF
	End If
	
	If apintEditFlg <> P_CON_HYOJI_KENSAKU Then
		apstrHeader = "対象年  ： "
	End If
	
	'ﾍｯﾀﾞ		  
	apstrHeader = apstrHeader & left(xYearF,4) & "年度"
	
	'FROMとTOが同じ日付なら、"～" を表示しない
	If apstrDateT <> apstrDateF Then
		apstrHeader = apstrHeader & " ～ " & left(xYearT,4) & "年度"
	End If
	
	apstrHeader = apstrHeader & _
				  "　" & _
				  left(xDateFF,4) & "年" & _
				  mid(xDateFF,6,2) & "月" & _
				  right(xDateFF,2) & "日" & _
				  " ～ " & _
				  left(xDateTT,4) & "年" & _
				  mid(xDateTT,6,2) & "月" & _
				  right(xDateTT,2) & "日" 
		
	'月度指定
	Case "2"
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF
		Call csChangeGetudo(apstrDateF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFF,xDateTF)
		
		'②明細対象期間TO -> "範囲"の場合のみ
		If CInt(apintKikan) = 2 Then
			apstrDateT = xYearT & "/" & xMonthT
			Call csChangeGetudo(apstrDateT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFT,xDateTT)
		Else
			'対象期間(単日)
			apstrDateT = apstrDateF
			xDateFT = xDateFF
			xDateTT = xDateTF
		End If
		
		'ﾍｯﾀﾞ
		If apintEditFlg <> P_CON_HYOJI_KENSAKU Then
			apstrHeader = "対象月  ： "
		End If

		'ﾍｯﾀﾞ		  
		apstrHeader = apstrHeader & xYearF & "年" & xMonthF & "月度"
		
		'FROMとTOが同じ日付なら、"～" を表示しない
		If apstrDateT <> apstrDateF Then
			apstrHeader = apstrHeader & " ～ " & _
			              xYearT & "年" & xMonthT & "月度"
		End If
	
		apstrHeader = apstrHeader & "　" & _
					  left(xDateFF,4) & "年" & _
					  mid(xDateFF,6,2) & "月" & _
					  right(xDateFF,2) & "日" & _
					  " ～ " & _
					  left(xDateTT,4) & "年" & _
					  mid(xDateTT,6,2) & "月" & _
					  right(xDateTT,2) & "日" 
					  
	'日指定
	Case "3"
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF & "/" & xDateF
		'②明細対象期間TO -> "範囲"の場合のみ
		If CInt(apintKikan) = 2 Then
			apstrDateT = xYearT & "/" & xMonthT & "/" & xDateT
		Else
			'対象期間(単日)
			apstrDateT = apstrDateF
		End If

		'ﾍｯﾀﾞ
		If apintEditFlg <> P_CON_HYOJI_KENSAKU Then
			apstrHeader = "対象日  ： "
		End If
		
		'FROM～TOが同じ日は、曜日も表示する
		If apstrDateF = apstrDateT Then
			apstrHeader = apstrHeader & _
						  left(apstrDateF,4) & "年" & _
						  mid(apstrDateF,6,2) & "月" & _
						  right(apstrDateF,2) & "日" & _
						  "(" & weekdayname(CInt(weekday(apstrDateF)),true) & ")"
						  
		Else
			apstrHeader = apstrHeader & _
						  left(apstrDateF,4) & "年" & _
						  mid(apstrDateF,6,2) & "月" & _
						  right(apstrDateF,2) & "日" & _
						  " ～ " & _
						  left(apstrDateT,4) & "年" & _
						  mid(apstrDateT,6,2) & "月" & _
						  right(apstrDateT,2) & "日"
		End If
	End Select
	
	'対象期間相違チェック(対象期間が異なる場合、総合計表示なし)
	If xDateFF <> apstrDateFF and apstrDateFF <> "" Then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg = False
	End If
	
	If xDateTT <> apstrDateTT and apstrDateTT <> "" Then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg = False
	End If
	
	'比較用に対象期間開始～終了日をグローバル変数にｾｯﾄ
	apstrDateFF = xDateFF
	apstrDateTT = xDateTT
	
	
	'戻り値設定
	afGetHiduke = True

End Function
%>

<%
Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim fName
	Dim iWhichRpt
	Dim bRunSuccess
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G客層別売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY "
	
	Select Case apintsort
		Case 1	'コード順
			xSql = xSql & " 客層CD ASC, 客層名称 ASC "
		Case 2	'組数順
			xSql = xSql & " 組数 DESC, 客層CD ASC " 
		Case 3	'客数順
			xSql = xSql & " 客数 DESC, 客層CD ASC "
	End Select	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar150g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	Select Case apintsort
	Case 1,2	'コード順・組数順
		xobjSvf.AddItemAssign "縦横軸名称","横軸１：組数　横軸２：構成比　縦軸：客層"
		xobjSvf.AddItemAssign "縦軸名称", "組数（組）"
	Case 3	'客数順
		xobjSvf.AddItemAssign "縦横軸名称","横軸１：客数　横軸２：構成比　縦軸：客層"
		xobjSvf.AddItemAssign "縦軸名称", "客数（人）"
	End Select
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar150/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afGraphHTML = True
End Function
%>

<%
Function afCreateSQLForGetMeisai()
'************************************************************************
'*  関数名　　: Function afCreateSQLForGetMeisai() 
'*  機能概要　: 明細取得用SQL作成(PDF帳票/明細出力用)
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
Dim xSql

	afCreateSQLForGetMeisai = ""

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVA_客層別売上2"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	
	'条件フラグON時、店舗コードを条件に含める
	If CInt(apintAddJyoken) = 1 Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR,店舗CD),5)) = " & apstrSelectTenpoCd & " "
	End If
	
	'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
	If CInt(apintWkCreate) = 1 Then
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	Else
		xSql = xSql & "   AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If

	xSql = xSql & " ORDER BY "

	Select Case CInt(apintFcKbn)
		'ｻﾞｰ・SVR時は自企業優先
		Case "2", "3"
			xSql = xSql & " CASE WHEN 企業CD = " & apstrKigyoCd & " THEN 0 ELSE 企業CD END,店舗CD"
		Case Else
			xSql = xSql & " 企業CD,店舗CD"
	End Select 

	Select Case apintsort
		Case 1	'コード順
			xSql = xSql & ", 客層CD ASC, 客層名称 ASC "
		Case 2	'組数順
			xSql = xSql & ", 組数 DESC, 客層CD ASC " 
		Case 3	'客数順
			xSql = xSql & ", 客数 DESC, 客層CD ASC "
		Case 4	'金額順
			xSql = xSql & ", 金額 DESC, 客層CD ASC "
	End Select	
	
	'戻り値設定
	afCreateSQLForGetMeisai = xSql
	
End Function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  機能概要　: PDF帳票表示
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim fName
	Dim iWhichRpt
	Dim bRunSuccess
	
On Error Resume Next
	
	afReportHTML = False
	
	'明細取得SQL取得
	xSql = afCreateSQLForGetMeisai()
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar150")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar150.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar150/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
			// Wk未作成時のみ詳細分析ボタンを表示
			if('<%=apintWkCreate%>' == '0'){
				asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			}
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
Function afMakeSql()
'************************************************************************
'*  関数名　　: Function afMakeSql()
'*  機能概要　: SQL作成(PDFレポート/明細表示時、wkINSERT用ﾃﾞｰﾀの取得)
'*  引数　　　: なし
'*  戻り値　　: 成功:True / 失敗:False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'*  更新履歴　: Rev 13.6.4  「客単価」「金額」「金額構成比」追加 by 佐藤
'************************************************************************
Dim xSql			    '検索SQL文
Dim xSort               'ソート順
Dim xTblNm              '取得対象Tbl名
Dim xColNm              '取得対象ｶﾗﾑ名
Dim xstrJoinSql			'帳票表示設定取得用:結合SQL
Dim xstrItemKigyoCD_L   '帳票表示設定取得用:企業CDL
Dim xstrItemKigyoNM_L   '帳票表示設定取得用:企業名称L
Dim xstrItemKigyoDisp_R '帳票表示設定取得用:企業R
Dim xstrItemTenpoNM     '帳票表示設定取得用:店舗名称

	'対象期間(年月日)により、取得ｶﾗﾑ名を設定
	Select Case apintJyoken
	Case 1
	'【年】
		xColNm = "売上年度"
	Case 2
	'【月】
		xColNm = "売上年月"
	Case 3
	'【日】
		xColNm = "売上日"
	End Select


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	'検索条件によって使用ﾌｧｲﾙを変更する
	If apintJyoken = "3" Then
		xTblNm = "A_日別客層F"
	Else
		xTblNm = "A_月別客層F"
	End If
	
	'ソート順設定
	Select Case CInt(apintsort)
	Case 1
		xSort = "コード順"
	Case 2
		xSort = "組数順"
	Case 3
		xSort = "客数順"	
	Case 4
		xSort = "金額順"	
	End Select



	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "     '" & apstrSessionID & "' "
	xSql = xSql & "		, '" & apstrSysDate & "' "		
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	
	'ﾍｯﾀﾞ文言
	If apintJyoken = "3" And apstrDateF = apstrDateT Then
		'日指定でTOとFROMが同一日の場合、天候を追加
		xSql = xSql & " , '" & apstrHeader & "'" & " + WK_TBL.天候名称 "
	Else
		xSql = xSql & "     , '" & apstrHeader & "' "
	End If
	xSql = xSql & "     , '" & xSort & "' "
	xSql = xSql & "     , WK_TBL.客層CD"
	xSql = xSql & "     , WK_TBL.客層名称"
	xSql = xSql & "     , WK_TBL.合計組数"
	xSql = xSql & "     , CASE WHEN ISNULL(WK_TBL.合計組数, 0) <> 0 AND ISNULL(WK_合計.総合計組数, 0) <> 0 THEN "
	xSql = xSql & "       ROUND(WK_TBL.合計組数 / WK_合計.総合計組数 * 100, 1) ELSE 0 END AS 組数構成比 "
	xSql = xSql & "     , WK_TBL.合計客数"
	xSql = xSql & "     , CASE WHEN ISNULL(WK_TBL.合計客数 , 0) <> 0 AND ISNULL(WK_合計.総合計客数, 0) <> 0 THEN "
	xSql = xSql & "       ROUND(WK_TBL.合計客数 / WK_合計.総合計客数 * 100, 1) ELSE 0 END AS 客数構成比"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R
	xSql = xSql & "     , (SELECT ISNULL(max(行番号), 0) FROM SVA_客層別売上2) + "
	xSql = xSql & "       ROW_NUMBER() OVER ( ORDER BY WK_TBL.企業CD, WK_TBL.店舗CD, WK_TBL.客層CD) "
	
	
	'2013/06/04 add --------------------------------------------
	xSql = xSql & "     ,CASE WHEN ISNULL (WK_TBL.合計客数, 0) <> 0 "
	xSql = xSql & "			  THEN ROUND(WK_TBL.合計金額 / WK_TBL.合計客数,0) "
	xSql = xSql & "			  ELSE 0 "
	xSql = xSql & "      END AS 客単価 "
	xSql = xSql & "     ,WK_TBL.合計金額 "
	xSql = xSql & "     ,CASE WHEN ISNULL (WK_TBL.合計金額, 0) <> 0 AND ISNULL (WK_合計.総合計金額, 0) <> 0 "
	xSql = xSql & "			  THEN ROUND (WK_TBL.合計金額 / WK_合計.総合計金額 * 100, 1) "
	xSql = xSql & "			  ELSE 0 "
	xSql = xSql & "      END AS 金額構成比 "
	'2013/06/04 add --------------------------------------------
	
	xSql = xSql & " FROM ("

	'SELECT
	If apintJyoken = "3" And apstrDateF = apstrDateT Then
		'日指定で1日のときは天候を取得
		xSql = xSql & "SELECT A_日別客層F.企業CD,A_日別客層F.店舗CD,A_日別客層F.客層CD,M_客層.客層名称, "
		xSql = xSql & " SUM(A_日別客層F.組数) AS 合計組数,SUM(A_日別客層F.客数) AS 合計客数,"

		'2013/06/04 add --------------------------------------------
		xSql = xSql & " SUM(A_日別客層F.金額) AS 合計金額,"
		'2013/06/04 add --------------------------------------------
		
		
		xSql = xSql & " ISNULL(A_日別売上F.天候,0) AS 天候, "
		'ﾍｯﾀﾞ用に天候名称を取得
		xSql = xSql & " CASE WHEN ISNULL(A_日別売上F.天候,0) = 1 THEN ' 天候：晴' "
		xSql = xSql & "      WHEN ISNULL(A_日別売上F.天候,0) = 2 THEN ' 天候：曇' "
		xSql = xSql & "      WHEN ISNULL(A_日別売上F.天候,0) = 3 THEN ' 天候：雨' "
		xSql = xSql & "      WHEN ISNULL(A_日別売上F.天候,0) = 4 THEN ' 天候：雪' "
		xSql = xSql & "      WHEN ISNULL(A_日別売上F.天候,0) = 0 THEN ' 天候：未入力' "
		xSql = xSql & " ELSE ' 天候：その他' "
		xSql = xSql & " END AS 天候名称 "
		xSql = xSql & "FROM "
		' 過去実績に対応
		xSql = xSql & cfGetJissekiDataSubQuery("A_日別客層F",apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyo,apstrSelTenpo,"",False)
		xSql = xSql & "  LEFT JOIN "
		' 過去実績に対応
		xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyo,apstrSelTenpo,"",False)
		xSql = xSql & "  ON A_日別客層F.企業CD=A_日別売上F.企業CD AND "
		xSql = xSql & "     A_日別客層F.店舗CD=A_日別売上F.店舗CD AND "
		xSql = xSql & "     A_日別売上F.売上日 = '" & apstrDateF & "' "
		
		
		'--------------------------------------------
		'xSql = xSql & "     ,M_客層 "
		xSql = xSql & " Left Join M_客層 "
		xSql = xSql & " ON "  & xTblNm & ".企業CD = M_客層.企業CD "
		xSql = xSql & " AND "  & xTblNm & ".客層CD = M_客層.客層CD"
		'--------------------------------------------		
		
	Else
		xSql = xSql & "SELECT " & xTblNm & ".企業CD," & xTblNm & ".店舗CD," & xTblNm & ".客層CD,M_客層.客層名称, "
		xSql = xSql & " SUM(" & xTblNm & ".組数) AS 合計組数, "
		xSql = xSql & " SUM(" & xTblNm & ".客数) AS 合計客数, "
	'2013/06/04 add --------------------------------------------
		xSql = xSql & " SUM(" & xTblNm & ".金額) AS 合計金額 "
	'2013/06/04 add --------------------------------------------
		
		xSql = xSql & " FROM "
		'過去実績に対応
		xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyo,apstrSelTenpo,"",False)
		
		'--------------------------------------------
		'xSql = xSql & ",M_客層 "
		xSql = xSql & " Left Join M_客層 "
		xSql = xSql & " ON "  & xTblNm & ".企業CD = M_客層.企業CD "
		xSql = xSql & " AND "  & xTblNm & ".客層CD = M_客層.客層CD"
		'--------------------------------------------
	End If

	'WHERE句
	xSql = xSql & " WHERE " 
	xSql = xSql & xTblNm & ".企業CD = " & apstrSelKigyo & " AND "
	If apstrDateF = apstrDateT Then
		xSql = xSql & xTblNm & "." & xColNm & "= '" & apstrDateF & "' "
	Else
		xSql = xSql & xTblNm & "." & xColNm & ">= '" & apstrDateF & "' AND "
		xSql = xSql & xTblNm & "." & xColNm & " <= '" & apstrDateT & "'"
	End If
	
	'2013/06/04 add --------------------------------------------
	'xSql = xSql & " AND (" & xTblNm & ".組数 > 0 OR " & xTblNm & ".客数 > 0)"
	xSql = xSql & " AND (" & xTblNm & ".組数 > 0 OR " & xTblNm & ".客数 > 0 OR " & xTblNm & ".金額 > 0)"
	'2013/06/04 add --------------------------------------------
	
	
	'GROUP BY句		
	If apintJyoken = "3" and apstrDateF = apstrDateT Then
		'日度かつFROM=TOの場合は天候を含む
		xSql = xSql & " GROUP BY "
		xSql = xSql & "  A_日別売上F.天候,A_日別客層F.企業CD,A_日別客層F.店舗CD, "
		xSql = xSql &    xTblNm & ".客層CD,M_客層.客層名称 "
	Else
		xSql = xSql & " GROUP BY "
		xSql = xSql & xTblNm & ".企業CD," & xTblNm & ".店舗CD,"
		xSql = xSql & xTblNm & ".客層CD,M_客層.客層名称 "
	End If
	
	xSql = xSql & "       ) WK_TBL"
	
	'店舗絞込みSQL
	xSql = xSql & " INNER JOIN M_店舗 ON "
	xSql = xSql & "  WK_TBL.企業CD = M_店舗.企業CD AND WK_TBL.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyo, apstrSelTenpo)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "ON "
	xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	
	'構成比算出用に企業ごとの客数・組数の合計を取得
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "  SELECT "
	xSql = xSql &     xTblNm & ".企業CD, "
	xSql = xSql &     xTblNm & ".店舗CD, "
	xSql = xSql & "   SUM(" & xTblNm & ".組数) AS 総合計組数, "
	xSql = xSql & "   SUM(" & xTblNm & ".客数) AS 総合計客数, "

	'2013/06/04 add --------------------------------------------
	xSql = xSql & "   SUM(" & xTblNm & ".金額) AS 総合計金額 "
	'2013/06/04 add --------------------------------------------

	xSql = xSql & "  FROM "
	xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyo,apstrSelTenpo,"",False)
	'WHERE句
	xSql = xSql & " WHERE " 
	xSql = xSql & xTblNm & ".企業CD = " & apstrSelKigyo & " AND "
	If apstrDateF = apstrDateT Then
		xSql = xSql & xTblNm & "." & xColNm & "= '" & apstrDateF & "' "
	Else
		xSql = xSql & xTblNm & "." & xColNm & ">= '" & apstrDateF & "' AND "
		xSql = xSql & xTblNm & "." & xColNm & " <= '" & apstrDateT & "'"
	End If
	
	'2013/06/04 add --------------------------------------------
	'xSql = xSql & " AND (" & xTblNm & ".組数 > 0 OR " & xTblNm & ".客数 > 0)"
	xSql = xSql & " AND (" & xTblNm & ".組数 > 0 OR " & xTblNm & ".客数 > 0 OR " & xTblNm & ".金額 > 0)"
	'2013/06/04 add --------------------------------------------
	
	
	'GROUP BY
	xSql = xSql & " GROUP BY "
	xSql = xSql & xTblNm & ".企業CD," & xTblNm & ".店舗CD"
	xSql = xSql & ") WK_合計 ON "
	xSql = xSql & " WK_TBL.企業CD = WK_合計.企業CD AND WK_TBL.店舗CD = WK_合計.店舗CD "

	'帳票設定SQLのJOIN
	xSql = xSql & xstrJoinSql
	
	'ORDER BY句
	Select Case apintsort 
	Case 1	'コード順
		xSql = xSql & " ORDER BY 店舗CD ASC,客層CD ASC,客層名称 ASC " 
	Case 2	'組数順
		xSql = xSql & " ORDER BY 店舗CD ASC,合計組数 DESC,客層CD ASC "
	Case 3	'客数順
		xSql = xSql & " ORDER BY 店舗CD ASC,合計客数 DESC,客層CD ASC "
	Case 4	'金額順
		xSql = xSql & " ORDER BY 店舗CD ASC,合計金額 DESC,客層CD ASC "
	End Select

	afMakeSql = xSql

End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt
'*  機能概要    : ﾚﾎﾟｰﾄ表示
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.7.14  新規作成  by 池松
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xInsSql
	
	'戻り値初期化
	afOpenRpt = False

    Set xParameterList = Nothing    'パラメータ化クエリ対応は保留
	'ワークテーブルDELETE
	xSql = "DELETE FROM SVA_客層別売上2 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND 企業CD = " & apstrSelKigyo
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afOpenRpt(crw.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        afOpenRpt = False
        If xDBResult.IsSystemRetryPossible() Then
            Call asErrorHTML(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	'INSERT対象ﾃﾞｰﾀ取得のSQL文を取得する
	xInsSql = afMakeSql()

	'INSERT処理
	xSql = "INSERT INTO SVA_客層別売上2 ("
	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 対象日, "
	xSql = xSql & " ｿｰﾄ順, 客層CD, 客層名称, 組数, 組数構成比, 客数, 客数構成比, 企業名称R, 行番号 "
	xSql = xSql & ",客単価,金額,金額構成比 "
	xSql = xSql & ")"
	xSql = xSql & xInsSql
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afOpenRpt(crw.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'INSERT件数0件時はエラー
        If xDBResult.RecordCnt <> 0 Then
            apDataFlg = True
        End If
    Case Else
        'SQL_NG
        afOpenRpt = False
        If xDBResult.IsSystemRetryPossible() Then
            Call asErrorHTML(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	afOpenRpt = True

End Function
%>

<%
Function afInsertTotalData()
'************************************************************************
'*  関数名      : Function afInsertTotalData
'*  機能概要    : 総合計Wkデータ作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.7.14 新規作成  by 池松
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 13.6.4  「客単価」「金額」「金額構成比」追加 by 佐藤
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xCnt
Dim xTaisyobi
Dim xTanjituFlg

	'戻り値初期化
	afInsertTotalData = False
	
	'単日指定でFROMとTOが同じ場合、ﾍｯﾀﾞ文言を変更(天気を入れない)
	xTanjituFlg = False
	If apintJyoken = "3" And apstrDateF = apstrDateT Then
		'日指定でTOとFROMが同一日の場合
		xTaisyobi = apstrHeader
		xTanjituFlg = True
	End If
	
    Set xParameterList = Nothing    'パラメータ化クエリ対応は保留
	'SQL作成
	xSql = "INSERT INTO SVA_客層別売上2 ("
	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 対象日, "
	xSql = xSql & " ｿｰﾄ順, 客層CD, 客層名称, 組数, 組数構成比, 客数, 客数構成比, 企業名称R, 行番号 "
	
	'2013/06/04 add
	xSql = xSql & ",客単価,金額,金額構成比"
	
	xSql = xSql & ")"
	'SELECT文
	xSql = xSql & " SELECT SVA_客層別売上2.SESSIONID, SVA_客層別売上2.作成日時, 99999999, "
	xSql = xSql & "        SVA_客層別売上2.企業CDL, SVA_客層別売上2.企業名称L, 99999, '', "
	'単日同一日の場合、DBの対象日からの取得を行わない(天気が異なる場合、ｸﾞﾙｰﾌﾟ化できないため)
	If xTanjituFlg = True Then
		xSql = xSql & "    '" & xTaisyobi & "', "
	Else
		xSql = xSql & "        SVA_客層別売上2.対象日, "
	End If
	xSql = xSql & "        SVA_客層別売上2.ソート順, WK_客層別合計.客層CD, "
	xSql = xSql & "        WK_客層別合計.客層名称, WK_客層別合計.組数計, "
	xSql = xSql & "        CASE WHEN ISNULL(WK_客層別合計.組数計, 0) <> 0 AND ISNULL(WK_総合計.組数総合計, 0) <> 0 THEN"
	xSql = xSql & "					ROUND(WK_客層別合計.組数計 / WK_総合計.組数総合計 * 100, 1) "
	xSql = xSql & "				ELSE"
	xSql = xSql & "					0"
	xSql = xSql & "				END AS 組数構成比, "
 	xSql = xSql & "        WK_客層別合計.客数計, "
	xSql = xSql & "        CASE WHEN ISNULL(WK_客層別合計.客数計, 0) <> 0 AND ISNULL(WK_総合計.客数総合計, 0) <> 0 THEN"
	xSql = xSql & "					ROUND(WK_客層別合計.客数計 / WK_総合計.客数総合計 * 100, 1)"
	xSql = xSql & "				ELSE"
	xSql = xSql & "					0"
	xSql = xSql & "				END AS 客数構成比 "
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , (SELECT max(行番号) FROM SVA_客層別売上2) + ROW_NUMBER() OVER ( ORDER BY WK_客層別合計.客層CD)"

	'2013/06/04 add
	'客単価
	xSql = xSql & "        ,CASE WHEN ISNULL(WK_客層別合計.金額計, 0) <> 0 AND ISNULL(WK_客層別合計.客数計, 0) <> 0 THEN"
	xSql = xSql & "					ROUND(WK_客層別合計.金額計 / WK_客層別合計.客数計, 0)"
	xSql = xSql & "				ELSE"
	xSql = xSql & "					0"
	xSql = xSql & "				END AS 客単価 "		
	'金額
 	xSql = xSql & "        ,WK_客層別合計.金額計 "
	'金額構成比
	xSql = xSql & "        ,CASE WHEN ISNULL(WK_客層別合計.金額計, 0) <> 0 AND ISNULL(WK_総合計.金額総合計, 0) <> 0 THEN"
	xSql = xSql & "					ROUND(WK_客層別合計.金額計 / WK_総合計.金額総合計 * 100, 1)"
	xSql = xSql & "				ELSE"
	xSql = xSql & "					0"
	xSql = xSql & "				END AS 金額構成比 "	
	
	xSql = xSql & " FROM SVA_客層別売上2 "
	'客層ごとの合計取得
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "  SELECT 客層CD, 客層名称, SUM(組数) AS 組数計, SUM(客数) AS 客数計 "
	
	'2013/06/04 add
	xSql = xSql & "  , SUM(金額) AS 金額計 "

	xSql = xSql & "  FROM SVA_客層別売上2 "
	xSql = xSql & "  WHERE  "
	xSql = xSql & "   SESSIONID = " & apstrSessionID & " AND "
	xSql = xSql & "   作成日時  = '" & apstrSysDate & "' " 
	xSql = xSql & "  GROUP BY 客層CD, 客層名称 "
	xSql = xSql & " ) WK_客層別合計 ON "
	xSql = xSql & " WK_客層別合計.客層CD = SVA_客層別売上2.客層CD "
	'総合計を取得
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "  SELECT SESSIONID, 作成日時, SUM(組数) AS 組数総合計, SUM(客数) AS 客数総合計 "
	'2013/06/04 add
	xSql = xSql & "  , SUM(金額) AS 金額総合計 "
	
	xSql = xSql & "  FROM SVA_客層別売上2 "
	xSql = xSql & "  GROUP BY SESSIONID, 作成日時 "
	xSql = xSql & " ) WK_総合計 ON "
	xSql = xSql & " WK_総合計.SESSIONID = SVA_客層別売上2.SESSIONID AND "
	xSql = xSql & " WK_総合計.作成日時 = SVA_客層別売上2.作成日時 "
	'WHERE句
	xSql = xSql & " WHERE "
	xSql = xSql & "   SVA_客層別売上2.SESSIONID = " & apstrSessionID & " AND "
	xSql = xSql & "   SVA_客層別売上2.作成日時  = '" & apstrSysDate & "' " 
	'GROUP BY
	xSql = xSql & " GROUP BY "
	xSql = xSql & " WK_客層別合計.組数計, WK_客層別合計.客数計, "	
	xSql = xSql & " WK_客層別合計.客層CD, WK_客層別合計.客層名称, "
	xSql = xSql & " WK_総合計.組数総合計, WK_総合計.客数総合計, SVA_客層別売上2.SESSIONID, "
	xSql = xSql & " SVA_客層別売上2.作成日時, SVA_客層別売上2.企業CDL, SVA_客層別売上2.企業名称L, "

	
	'単日同一日の場合、対象日を含めない
	If xTanjituFlg = False Then
		xSql = xSql & " SVA_客層別売上2.対象日, "
	End If
	
	xSql = xSql & " SVA_客層別売上2.ソート順 "
	
	'2013/06/04 add
	xSql = xSql & " ,WK_客層別合計.金額計, WK_総合計.金額総合計 "	

	'ORDER BY句
	Select Case apintsort 
	Case 1	'コード順
		xSql = xSql & " ORDER BY 客層CD ASC,WK_客層別合計.客層名称 ASC " 
	Case 2	'組数順
		xSql = xSql & " ORDER BY WK_客層別合計.組数計 DESC,WK_客層別合計.客層CD ASC "
	Case 3	'客数順
		xSql = xSql & " ORDER BY WK_客層別合計.客数計 DESC,WK_客層別合計.客層CD ASC "
	Case 4	'金額順
		xSql = xSql & " ORDER BY WK_客層別合計.金額計 DESC,WK_客層別合計.客層CD ASC "
	End Select
		
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTotalData(crw.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'INSERT件数0件時はエラー
        If xDBResult.RecordCnt <> 0 Then
            apDataFlg = True
        End If
    Case Else
        'SQL_NG
        afInsertTotalData = False
        If xDBResult.IsSystemRetryPossible() Then
            Call asErrorHTML(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	afInsertTotalData = True
	
End Function
%>

<%
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名      : Function afInsertWkData_Graph
'*  機能概要    : WKデータ作成(グラフ)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.7.14  新規作成  by 池松
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
	Dim xstrTitle		'ﾍｯﾀﾞ文言
	Dim xstrTitleDate	'ﾍｯﾀﾞ文言(日付部)
	Dim xStrTitleTenpo  'ﾍｯﾀﾞ文言(店舗名)
	Dim xSubQuery       'SQL サブクエリ
	Dim xTenpoData      'ﾏﾙﾁｾﾚｸﾄでの選択店舗
	Dim xTenpoSelCnt    'ﾏﾙﾁｾﾚｸﾄ選択件数
	Dim xTenpoName      '取得店舗名
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "客層別売上"
	
	'対象期間によって、ﾍｯﾀﾞ文言の日付部分を編集する
	xstrTitleDate = ""
	Select Case CStr(apintJyoken)
	Case "1"	'年度指定
		If apstrDateF = apstrDateT Then
			xstrTitleDate = apstrDateT & "年度　"
		Else
			xstrTitleDate = apstrDateF & "年度～" & apstrDateT & "年度　"
		End If
	Case "2"	'月度指定
		If apstrDateF = apstrDateT then
			xstrTitleDate = apstrDateT & "月度　"
		Else
			xstrTitleDate = apstrDateF & "月度～" & apstrDateT & "月度　"
		End If
	Case "3"	'日指定
		If apstrDateF = apstrDateT Then
			xstrTitleDate = apstrDateT & "　"
		Else
			xstrTitleDate = apstrDateF & "～" & apstrDateT & "　"
		End If
	End Select

	Select Case CInt(apintsort)
	Case 1,2	'コード順/組数順
		xSubQuery = "SELECT "
		xSubQuery = xSubQuery & " 客層CD,客層名称,SUM(合計組数) AS 組数 ,SUM(前年合計組数) AS 前年組数"
		xSubQuery = xSubQuery & " FROM( "
		xSubQuery = xSubQuery & afMakeSql_Graph(P_CON_THISYEAR,0)
		xSubQuery = xSubQuery & " UNION " & afMakeSql_Graph(P_CON_LASTYEAR,0)
		xSubQuery = xSubQuery & " ) AS a "
		xSubQuery = xSubQuery & " GROUP BY a.客層CD,a.客層名称 " 
	Case 3	'客数順
		xSubQuery = "SELECT "
		xSubQuery = xSubQuery & " 客層CD,客層名称,sum(合計客数) as 客数 ,sum(前年合計客数) as 前年客数"
		xSubQuery = xSubQuery & " FROM( "
		xSubQuery = xSubQuery & afMakeSql_Graph(P_CON_THISYEAR,1)
		xSubQuery = xSubQuery & " UNION " & afMakeSql_Graph(P_CON_LASTYEAR,1)
		xSubQuery = xSubQuery & " ) AS a "
		xSubQuery = xSubQuery & " GROUP BY a.客層CD,a.客層名称 " 
	End Select
	
	'ｸﾞﾗﾌﾀｲﾄﾙの設定
	xStrTitleTenpo = ""
	'ﾏﾙﾁｾﾚｸﾄでの選択店舗を","で分割する(選択店舗数カウント用)
	xTenpoData = split(apstrSelTenpo, ",")
	xTenpoSelCnt = Ubound(xTenpoData)
	
	'店舗が未選択 ⇒ (全店舗選択)
	If apstrSelTenpo = "0" Then
		xStrTitleTenpo = " 【全店舗合計】"
	'複数店舗が選択 ⇒ (合計)
	ElseIf xTenpoSelCnt > 0 Then
		xStrTitleTenpo = " 【合計】"
	Else
		'単一店舗選択 ⇒ 店舗名称取得
		xSql = "SELECT "
		xSql = xSql & "店舗名称 FROM M_店舗"
		'店舗絞り込みSQL
		xSql = xSql & " INNER JOIN ("
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyo, xTenpoData(0))
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & "ON "
		xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		Select Case cfGetSearchData(xSql,xTenpoName,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_SUCCESS
			If xTenpoName <> "" and isnull(xTenpoName) = False Then
				xStrTitleTenpo = " 【" + xTenpoName + "】"
			End If 
		End Select
	End If
	
    Set xParameterList = Nothing    'パラメータ化クエリ対応は保留
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G客層別売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 検索条件"
	xSql = xSql & "     , 客層CD"
	xSql = xSql & "     , 客層名称"
	xSql = xSql & "     , 組数"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 組数構成比"
	xSql = xSql & "     , 客数構成比"
	xSql = xSql & "     , 前年組数"
	xSql = xSql & "     , 前年客数" 
	xSql = xSql & "     , 前年組数構成比"
	xSql = xSql & "     , 前年客数構成比 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , '" & xstrTitle & xStrTitleTenpo & xstrTitleDate 	
	
	'検索条件
	Select Case CInt(apintsort)	
	Case  1	'コード順
		xSql = xSql &  "（コード順）' "
	Case  2	'組数順
		xSql = xSql &  "（組数順）' "
	Case  3	'客数順
		xSql = xSql &  "（客数順）'"
	End Select
	
	xSql = xSql & "     ,0 AS 改頁区分 "

	'検索条件
	Select Case CInt(apintsort)			
	Case  1, 2	'コード順、組数順
		xSql = xSql &  ", 0 "
	Case  3 	'客数順
		xSql = xSql &  ", 1 "
	End Select
	xSql = xSql & "     ,WK_Tbl.客層CD"
	xSql = xSql & "     ,ISNULL(WK_Tbl.客層名称, '')"
	'検索条件
	Select Case CInt(apintsort)	
	Case  1, 2	'コード順、組数順
		xSql = xSql & "     ,WK_Tbl.組数"
		xSql = xSql & "     ,0 AS 客数"
	Case  3 	'客数順
		xSql = xSql & "     ,0 AS 組数"
		xSql = xSql & "     ,WK_Tbl.客数"
	End Select
		xSql = xSql & "     ,0 AS 組数構成比"
		xSql = xSql & "     ,0 AS 客数構成比"
	'検索条件
	Select Case CInt(apintsort)	
	Case  1, 2	'コード順、組数順
		xSql = xSql & "     ,WK_Tbl.前年組数"
		xSql = xSql & "     ,0 AS 前年客数"
	Case  3 	'客数順
		xSql = xSql & "     ,0 AS 前年組数"
		xSql = xSql & "     ,WK_Tbl.前年客数"
	End Select
	xSql = xSql & "     ,0 AS 前年組数構成比"
	xSql = xSql & "     ,0 AS 前年客数構成比"
	
	xSql = xSql & " FROM("
	xSql = xSql & xSubQuery
	xSql = xSql & "     ) AS WK_Tbl"
	
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWkData_Graph(crw.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'INSERT件数0件時はエラー
        If xDBResult.RecordCnt <> 0 Then
            apDataFlg = True
        End If
    Case Else
        'SQL_NG
        afInsertWkData_Graph = False
        If xDBResult.IsSystemRetryPossible() Then
            Call asErrorHTML(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	afInsertWkData_Graph = True
End Function
%>

<%
Function afMakeSql_Graph(xDateFlg,xKyakusuFlg)
'************************************************************************
'*  関数名　　: Function afMakeSql_Graph(xDateFlg,xKyakusuFlg)
'*  機能概要　: SQL作成
'*  引数　　　: xDateFlg    /0:今年 1:前年
'*            : xKyakusuFlg /0:縦軸組数 1:縦軸客数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
Dim xTblNm       'ﾃﾞｰﾀ取得ﾃｰﾌﾞﾙ名
Dim xSql         'SQL句
Dim xSqlForSum   '合計組数部分SQL句
Dim xDateF       '検索対象期間開始日
Dim xDateT       '検索対象期間終了日
Dim xSelKigyoCd  '取得対象企業CD

	'初期化
	afMakeSql_Graph = ""

	'検索条件によって使用ﾌｧｲﾙを変更する
	If apintJyoken = "3" Then
		xTblNm = "A_日別客層F"
	Else
		xTblNm = "A_月別客層F"
	End If	

	If xDateFlg = P_CON_THISYEAR Then
		'今年
		xDateF = apstrDateF
		xDateT = apstrDateT
		If xKyakusuFlg = 0 then
			xSqlForSum = "SUM(" & xTblNm & ".組数) AS 合計組数,0 AS 前年合計組数"
		Else
			xSqlForSum = "SUM(" & xTblNm & ".客数) AS 合計客数,0 AS 前年合計客数"
		End If
	Else
		'前年
		xDateF = Format(DateAdd("yyyy",-1,apstrDateF),"yyyy/mm/dd")
		xDateT = Format(DateAdd("yyyy",-1,apstrDateT),"yyyy/mm/dd")
		If xKyakusuFlg = 0 Then
			xSqlForSum = "0 AS 合計組数,SUM(" & xTblNm & ".組数) AS 前年合計組数"
		Else
			xSqlForSum = "0 AS 合計客数,SUM(" & xTblNm & ".客数) AS 前年合計客数"
		End If
	End If
	
	'取得対象企業の設定(企業未選択時は条件に含めない)
	xSelKigyoCd = Request("selKigyoList")

	'SELECT
	xSql = "SELECT "
	xSql = xSql & xTblNm & ".客層CD,M_客層.客層名称 "
	xSql = xSql & "," & xSqlForSum
	xSql = xSql & " FROM " 
	
	'過去実績に対応
	xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,xDateF,xDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xSelKigyoCd,apstrSelTenpo,"",False)
	
	'ﾃｰﾌﾞﾙを結合
	xSql = xSql & " INNER JOIN M_客層 M_客層 ON "
	xSql = xSql &  xTblNm & ".企業CD = M_客層.企業CD AND " 
	xSql = xSql &  xTblNm & ".客層CD = M_客層.客層CD"
	'店舗絞り込み
	xSql = xSql & " INNER JOIN M_店舗 M_店舗 ON "
	xSql = xSql &  xTblNm & ".企業CD = M_店舗.企業CD AND "
	xSql = xSql &  xTblNm & ".店舗CD = M_店舗.店舗CD"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xSelKigyoCd, apstrSelTenpo)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "ON "
	xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	
	'WHERE句
	Select Case apintJyoken
	Case 1
	'【年】
		If xDateFlg = P_CON_THISYEAR Then
			'今年
			xDateF = apstrDateF
			xDateT = apstrDateT
		Else
			'前年
			xDateF = apstrDateF - 1
			xDateT = apstrDateT - 1
		End If
	
		xSql = xSql & " WHERE " 
		xSql = xSql &  xTblNm & ".売上年度 >= " & xDateF & " AND " 
		xSql = xSql &  xTblNm & ".売上年度 <= " & xDateT & " AND "
	
	Case 2
	'【月】
		xSql = xSql & " WHERE " 
		xSql = xSql &  xTblNm & ".売上年月 >= '" & left(xDateF,7) & "' AND " 
		xSql = xSql &  xTblNm & ".売上年月 <= '" & left(xDateT,7) & "' AND "
		
	Case 3
	'【日】
		If xDateF = xDateT Then
			xSql = xSql & " WHERE " 
			xSql = xSql &  xTblNm & ".売上日 = '" & xDateF & "' AND "
		Else
			xSql = xSql & " WHERE "
			xSql = xSql &  xTblNm & ".売上日 >= '" & xDateF & "' AND "
			xSql = xSql &  xTblNm & ".売上日 <= '" & xDateT & "' AND "
		End If
	End Select

	xSql = xSql &  "(" & xTblNm & ".組数 > 0 OR " & xTblNm & ".客数 > 0)"

	'GROUP BY句		
	xSql = xSql & " GROUP BY " & xTblNm & ".客層CD,M_客層.客層名称 " 

	afMakeSql_Graph = xSql

End Function
%>

<%
Function afGetKensakuData()
'************************************************************************
'*  関数名　　: function afGetKensakuData() 
'*  機能概要　: SVA_客層別売上2よりデータ取得(検索実行押下時)
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************
	Dim xResult
	Dim xSql
	Dim xDataCnt

	afGetKensakuData = False

	'明細取得用SQL文作成
	xSql = afCreateSQLForGetMeisai()

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xDataCnt,apstrMeisaiData,False)
	Select Case xResult	
	Case SQL_DATA_NONE
	'該当データ無し時の処理
		If apstrSelectTenpoCd = P_CON_TOTALSUM_CD and apintErrorCd <> 0 Then
			'総合計選択時、かつ対象期間ﾁｪｯｸｴﾗｰで総合計が出力されていない場合
			Call asErrorHTML(apintErrorCd)
		Else
			'総合計以外の場合
			Call asErrorHTML(SQL_DATA_NONE)
		End If
		Exit Function	
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asErrorHTML(SQL_DATA_DEL)
		Exit Function	
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function	
	Case else
	'明細HTML文作成
		Call asMakeMeisaiHTML()
	End Select

	afGetKensakuData = True
	
End Function
%>

<%
Sub asSetLinkURL()
'************************************************************************
'*  関数名　　: Sub asSetLinkURL() 
'*  機能概要　: 遷移先リンクURL設定
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************	

	'リンクの表示制御
	'総合計、ｼﾞｰ・ｻﾞｰ・SVRﾛｸﾞｲﾝ時はリンクを表示しない
	If apintFcKbn = 0 and apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then 
		If CInt(apintKikan) = 1 Then
			'１）「客層別売上入力」 -- 対象期間="単日指定・日次"時に表示
			If CInt(apintJyoken) = 3 Then 
				apstrLinkURL = P_CON_PAGE_TAF140
			End If
				
			'単日・月の場合は売上入力表示
			If CInt(apintJyoken) = 2 Then
				apstrLinkURL = P_CON_PAGE_TAF100
			End If
		Else
			'２）「売上入力」 -- 対象期間="範囲"時に表示
			If CInt(apintJyoken) = 2 Then
				'対象期間=月度 -- 1ヶ月以内ならリンクを表示
				apstrLinkURL = P_CON_PAGE_TAF100
			End If
				
			If CInt(apintJyoken) = 3 Then
				'対象期間=日次 -- 
				'TOとFROMが同一日であれば、「売上客層別入力」を表示
				If apstrDateF = apstrDateT Then
					apstrLinkURL = P_CON_PAGE_TAF140
				Else
					'月度範囲内であればリンクを表示
					apstrLinkURL = P_CON_PAGE_TAF100
				End If
			End If
		End If
	End If
	
	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If apstrLinkURL = P_CON_PAGE_TAF100 Then
		If Not cfCheckUseFunction_t("TAF100", False) Then
			apstrLinkURL = ""
		End if			
	ElseIf apstrLinkURL = P_CON_PAGE_TAF140 Then
		If Not cfCheckUseFunction_t("TAF140", False) Then
			apstrLinkURL = ""
		End if		
	End if

End Sub %>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML() 
'*  機能概要    : 明細HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.14 新規作成  by 池松
'*              : Rev 13.6.4  「客単価」「金額」「金額構成比」追加 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Dim xBGColor      '明細背景色
Dim xTotalKumiSu  '合計組数
Dim xTotalKyakuSu '合計客数
Dim xTotalKingaku '合計金額
Dim xIdx          'ﾙｰﾌﾟｶｳﾝﾀ

'2013/06/04 add
Dim xKyakuSu	  '客数
Dim xKumiSu		  '組数
Dim xKingaku	  '金額
	
	'合計初期化
	xTotalKumiSu  = 0
	xTotalKyakuSu = 0
	xTotalKingaku = 0
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If

	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
  <form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML(0) %>

<!-- 明細部 -->
	<br>
	<table width="940px" class="tbl_radius tbl_shadow tbl_border">
	  <colgroup>
	    <col width="70px" /><%'コード'%>
	    <col width="*" /><%'客層'%>
	    <col width="80px" /><%'組数'%>
	    <col width="80px" /><%'組数構成比'%>
	    <col width="80px" /><%'客数'%>
	    <col width="80px" /><%'客数構成比'%>
	    <col width="80px" /><%'客単価'%>
	    <col width="80px" /><%'金額'%>
	    <col width="80px" /><%'金額構成比'%>
	  </colgroup>
	  <tr>
	    <td class="cell_header cell_center">コード</td>
	    <td class="cell_header cell_center">客　　　　層</td>
	    <td class="cell_header cell_center">組　　数</td>
	    <td class="cell_header cell_center">組数構成比</td>
	    <td class="cell_header cell_center">客　　数</td>
	    <td class="cell_header cell_center">客数構成比</td>
	    <td class="cell_header cell_center">客単価</td>
	    <td class="cell_header cell_center">金　　額</td>
	    <td class="cell_header cell_center">金額構成比</td>
	  </tr>
<%  For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		
		'背景色設定
		xBGColor = "cell_field_even"
		If xIdx mod 2 = 0 Then
			'偶数行は背景色を変更
			xBGColor = "cell_field_odd"
		End If
		
		'組数・客数合計計算
		xKumiSu  = apstrMeisaiData(P_CON_COL_KUMISU, xIdx)
		xKyakuSu = apstrMeisaiData(P_CON_COL_KYAKUSU, xIdx)
		xKingaku = apstrMeisaiData(P_CON_COL_KINGAKU, xIdx)
		
		If isNull(xKumiSu)  Then xKumiSu = 0  End If
		If isNull(xKyakuSu) Then xKyakuSu = 0 End If	
		If isNull(xKingaku) Then xKingaku = 0 End If	

		xTotalKumiSu  = CLng(xTotalKumiSu) + CLng(xKumiSu)
		xTotalKyakuSu = CLng(xTotalKyakuSu) + CLng(xKyakuSu) 
		xTotalKingaku = CLng(xTotalKingaku) + CLng(xKingaku) 
	%>
		
		<tr>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%=apstrMeisaiData(P_CON_COL_KYAKUSO_CD, xIdx)%></td>
			<td class="cell_field cell_left <%=xBGColor%>">
			  <%=apstrMeisaiData(P_CON_COL_KYAKUSO_NM, xIdx)%></td>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%  If CStr(apstrMeisaiData(P_CON_COL_KUMISU, xIdx)) = "0" Then
			  		Response.Write apstrMeisaiData(P_CON_COL_KUMISU, xIdx)
			  	Else
			  		Response.Write FormatNumber(apstrMeisaiData(P_CON_COL_KUMISU, xIdx),0,0,0,-1)
			  	End If %></td>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KUMI_KOUSEIHI, xIdx),1)%>%</td>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <% If CStr(apstrMeisaiData(P_CON_COL_KYAKUSU, xIdx)) = "0" Then
			         Response.Write apstrMeisaiData(P_CON_COL_KYAKUSU, xIdx)
			     Else
			  	   Response.Write FormatNumber(apstrMeisaiData(P_CON_COL_KYAKUSU, xIdx),0,0,0,-1)
			     End If %></td>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KYAKU_KOUSEIHI, xIdx),1)%>%</td>
			    
			<!-- 2013/06/04 add -->
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%  If CStr(apstrMeisaiData(P_CON_COL_KYAKUTANKA, xIdx)) = "0" Then
			  		Response.Write apstrMeisaiData(P_CON_COL_KYAKUTANKA, xIdx)
			  	Else
			  		Response.Write FormatNumber(apstrMeisaiData(P_CON_COL_KYAKUTANKA, xIdx),0,0,0,-1)
			  	End If %>
			</td>		    
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%  If CStr(apstrMeisaiData(P_CON_COL_KINGAKU, xIdx)) = "0" Then
			  		Response.Write apstrMeisaiData(P_CON_COL_KINGAKU, xIdx)
			  	Else
			  		Response.Write FormatNumber(apstrMeisaiData(P_CON_COL_KINGAKU, xIdx),0,0,0,-1)
			  	End If %>
			</td>
			<td class="cell_field cell_right <%=xBGColor%>">
			  <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KINGAKU_KOUSEIHI, xIdx),1)%>%
			</td>
				  
		  		    
		</tr>	
<%  Next %>

<!-- 合計表示部 -->
	  <tr>
	    <td class="cell_header cell_center" colspan="2">合　　　　計</td>
	    <td class="cell_field cell_right"><%=FormatNumber(xTotalKumiSu,0,0,0,-1)%></td>
	    <td class="cell_field cell_right">&nbsp;</td>
	    <td class="cell_field cell_right"><%=FormatNumber(xTotalKyakuSu,0,0,0,-1)%></td>
	    <td class="cell_field cell_right">&nbsp;</td>
	    
	    <td class="cell_field cell_right">&nbsp;</td>
	    <td class="cell_field cell_right"><%=FormatNumber(xTotalKingaku,0,0,0,-1)%></td>
	    <td class="cell_field cell_right">&nbsp;</td>
	    
	  </tr>
	</table>
  </form>

<!-- 詳細分析ﾎﾞﾀﾝを表示する -->
<script language="javascript">
<!--
	// 詳細分析ボタン表示
	asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
	
	// 選択されている店舗CDをfrmKensakuに移送
	frmKensaku.hidSelKigyoCd.value = '<%=apMeisaiKigyoCd%>';
	frmKensaku.hidSelTenpoCd.value = '<%=apMeisaiTenpoCd%>';
	
	// 検索条件Cookie保存
	asjSetCookieForPageMove();
			
-->
</script>
<%
End Sub 
%>

<%
Sub asMakeKensakuInfoHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: xErr: ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'************************************************************************	
Dim xIdx
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xDivHeight    
Dim xLinkTitle    'リンク遷移先名称
Dim xDispLink     '遷移先リンク表示切替
Dim xDispPDFTbl   'PDFﾎﾞﾀﾝ領域表示切替
Dim xDispPDFAll   'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF      'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo 'PDF(店舗ﾛｸﾞｲﾝ時)ﾎﾞﾀﾝ表示切替
Dim xTaisyobi     '対象日文言

Dim xBackBtn
Dim xNextBtn
Dim xDispBtnTbl
	
	'出力順表示設定
	If CInt(apintSort) = 1 Then
		xSort = "コード順"
	ElseIf CInt(apintSort) = 2 Then
		xSort = "組数順"
	ElseIf CInt(apintSort) = 3 Then
		xSort = "客数順"
	Else
		xSort = "金額順"
	End If
	
	'次へ/前へボタン表示制御
	'初期化
	xBackBtn = "hidden"
	xNextBtn = "hidden"
	xDispBtnTbl = "display:none;"

	If apintTenpoKbn = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(総合計選択時以外かつ本部ログイン時のみ)
		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & _
			       Right("00000" & apstrSelTenpoData(0,xIdx), 5)
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < Ubound(apstrSelTenpoData, 2) Then
			xNextBtn = "visible"
		End If
	End If
	
	If xBackBtn = "visible" or xNextBtn = "visible" Then
		xDispBtnTbl = "display:block;"
	End If
	
	If apstrLinkURL <> "" Then
		xDispLink = "display:block;"
	Else
		xDispLink = "display:none;"
	End If
	
	'ﾘﾝｸｷｬﾌﾟｼｮﾝ設定
	xLinkTitle = ""
	If apstrLinkURL = P_CON_PAGE_TAF100 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF100
	ElseIf apstrLinkURL = P_CON_PAGE_TAF140 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF140
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTbl = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上かつ表示データがある場合、「全店舗」ﾎﾞﾀﾝを表示
	If apintTenpoKbn = 1 Then
	    If Ubound(apstrSelTenpoData, 2) > 0 and apDataFlg = True Then
		    xDispPDFAll = "display:block;"
	    End If
	End If
			
	'ｴﾗｰ発生時(検索データ無し)時も、ﾎﾞﾀﾝは表示しない
	If xErr <> SQL_DATA_NONE Then
		If apintTenpoKbn = 1 Then 
			'本部ﾛｸﾞｲﾝ時は「選択店舗PDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'店舗ﾛｸﾞｲﾝ時は「店舗PDF」ﾎﾞﾀﾝ
			xDispPDFTenpo = "display:block;"
		End If
	End If

	'PDF出力ﾎﾞﾀﾝ表示領域の切替
	If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	'検索情報高さ設定
	If cint(apintFcKbn) = 1 or CInt(apintFcKbn) = 2 Then
		xDivHeight = "55px"
	Else
		xDivHeight = "35px"
	End If
	
	'対象日文言設定
	If apstrSelectTenpoCd = P_CON_TOTALSUM_CD and apintErrorCd <> 0 Then
		'総合計で対象期間ﾁｪｯｸｴﾗｰ時、対象日は空白で表示する
		xTaisyobi = ""
	Else
		xTaisyobi = apstrMeisaiHeader
	End If
	
	'実績ﾃﾞｰﾀがある場合、ﾜｰｸより取得
	If xErr <> SQL_DATA_NONE Then
		xTaisyobi = apstrMeisaiData(P_CON_COL_HEADERSTR,0)
	End If
	
	'全データ存在ﾌﾗｸﾞ
	Dim xDataExistFlg
	xDataExistFlg = 0
	If apDataFlg = True Then
		xDataExistFlg = 1
	End If 
%>

<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
	<input type="hidden" name="hidDataExistFlg" value="<%=xDataExistFlg%>">
	<input type="hidden" name="hidErrorCd" value="<%=apintErrorCd%>">
	
<!-- 前へ / 次へボタン-->
	<br>
    <div class="divMeisaiJouken" style="width:820px;">
	<table style="<%=xDispBtnTbl%>">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%=xBackBtn%>" /></td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_left" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%=xNextBtn%>" />
	  </td></tr>
	</table>

<!-- 検索条件表示部 -->
	  <div class="divMeisaiFrame">
		<table>
		  <tr>
		    <td width="60px">対象日</td>
		    <td width="490px">：&nbsp;&nbsp;<%=xTaisyobi%></td>
		    <td width="50px">出力順</td>
		    <td>：&nbsp;&nbsp; <%=xSort%></td>
		  </tr>
<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する(総合計時除く)
	Dim xKigyoTitle
	xKigyoTitle = "企業名(R)"
	
	If CInt(apintFcKbn) = 2 Then
		xKigyoTitle = "企業名(E)"
	End If
	
	If CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2 Then 
%>
		  <tr>
		    <td width="60px"><%=xKigyoTitle%></td>
		    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
		  </tr>
<%  End If %>
		  
<% '店舗ログイン時は非表示
	if apintTenpoKbn = 1 Then %>
		  <tr>
			<td width="60px">店舗名</td>
		    <td colspan="3">：&nbsp;&nbsp;
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				For xIdx = 0 To Ubound(apstrSelTenpoData, 2) 
					xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
					If CStr(xVal) = CStr(apstrSelectTenpoCd) Then  %>
						<option value="<%=xVal%>" selected>
						  <%=apstrSelTenpoData(1, xIdx)%></option>
<%                  Else %>
				        <option value="<%=xVal%>">
				          <%=apstrSelTenpoData(1, xIdx)%></option>
<%                  End If %>
<%              Next %>
			  </select>
			  
		    </td>
		  </tr>
<%  Else %>
		<input type="hidden" name="selTenpoMeisai" value="<%=Right("00000000" & apstrKigyoCd, 8) & Right("00000" & apstrTenpoCd, 5)%>">
<%  End If %>
		</table>
	</div>

<!-- PDF出力ボタン-->	
	<br>
	<table style="<%=xDispPDFTbl%>">
	  <tr>
	    <td>
		  <img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
	           style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" /></td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
	           style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
	    </td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="店舗PDF出力"
	           style="<%=xDispPDFTenpo%>" onclick="asjOutPDFOnClick();" />
	  </td></tr>
	</table>
	
<!-- リンク表示 -->
	<br>
	<table style="<%=apstrDispLink%> width:940px;">
		<tr><td align="right">
			<a href="#" title="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=apstrLinkURL%>');">
			  <%=xLinkTitle%></a>
		</td></tr>
	</table>
  </div>
	
	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSelectSysDate%>">
<%
End Sub
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時：true / 失敗時：False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xSelKigyo
Dim xTblNm

xSelKigyo = Request("selKigyoList")
	
	afGetTenpoData = False

	'総合計のみ 選択時は、ｾﾚｸﾄﾎﾞｯｸｽ内容は「総合計」のみ
	If CInt(apintSyuturyoku) = 1 Then
		Redim apstrSelTenpoData(3,0)
		apstrSelTenpoData(0,0) = "99999"
		apstrSelTenpoData(1,0) = "★総合計★"
		apstrSelTenpoData(2,0) = "99999999"
		apMeisaiKigyoCd = "99999999"
		apMeisaiTenpoCd = "99999"
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd 

		'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業名設定 >> 総合計時企業名表示なしのため、処理不要
		If (CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2) Then
			If xSelKigyo = "0" Then
				apstrDispKigyoNm = ""
			Else
				If Not(afGetKigyoNm(Right("00000000" & xSelKigyo, 8))) Then
					Exit Function
				End If
			End If
		End If
		
		afGetTenpoData = True
		Exit Function
	End If
	
	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If apintTenpoKbn <> 1 Then
		'企業CD8桁0埋め + 店舗CD5桁0埋め
		apMeisaiKigyoCd = Right("00000000" & apstrKigyoCd, 8)
		apMeisaiTenpoCd = Right("00000" & apstrTenpoCd, 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
	Else
		'店舗名称の取得ﾃｰﾌﾞﾙを設定
		Select Case CInt(apintFcKbn)
		Case 0 '本部・店舗
			xTblNm = "MT_店舗選択表示"
		Case 1 'ｼﾞｰ
			xTblNm = "MT_店舗選択表示_See"
		Case 2 'ｻﾞｰ
			xTblNm = "MT_店舗選択表示_Sor"
		Case 3 'SVR
			xTblNm = "MT_店舗選択表示_Svr"
		End Select

		'SQL作成(閉店対応版)
		xSql = "SELECT WK_TBL.店舗CD, "
		xSql = xSql & " CASE WHEN WK_TBL.企業CD = 99999999 THEN '★総合計★' ELSE M_店舗.表示名称 END AS 店舗名称, "
		xSql = xSql & " WK_TBL.企業CD FROM ( "
		xSql = xSql & "   SELECT  SVA_客層別売上2.店舗CD, "
		xSql = xSql & "    SVA_客層別売上2.企業CD "
		xSql = xSql & "   FROM SVA_客層別売上2 " 
		xSql = xSql & "   WHERE SESSIONID = '" & Session.SessionID & "'"
	
		'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
		If CInt(apintWkCreate) = 1 Then
			xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		Else
			xSql = xSql & "   AND 作成日時 = '" & apstrSelectSysDate & "'"
		End If
	
		xSql = xSql & "   GROUP BY "
		xSql = xSql & "    SVA_客層別売上2.店舗CD, SVA_客層別売上2.企業CD "
	
		'SVA_客層別売上2にあるもの以外を抽出時は、基点日を考慮する
		Dim xKiten
		xKiten = Request("kitenbi")
			
		xSql = xSql & " UNION "
		xSql = xSql & " ( SELECT M_店舗.店舗CD, M_店舗.企業CD FROM M_店舗 "
		xSql = xSql & "  INNER JOIN ( "
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrSelTenpo)
		xSql = xSql & "	 ) WK_店舗選択 "
		xSql = xSql & " ON WK_店舗選択.企業CD = M_店舗.企業CD AND WK_店舗選択.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " )"
		'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「★総合計★」追加
		If apintSyuturyoku <> 0 Then
			xSql = xSql & " UNION ( SELECT 99999 AS 店舗CD, 99999999 AS 企業CD) "
		End If
		xSql = xSql & ") WK_TBL "
		'名称取得用JOIN
		xSql = xSql & " LEFT JOIN " & xTblNm & " M_店舗 ON "
		xSql = xSql & " M_店舗.表示企業CD = WK_TBL.企業CD AND "
		xSql = xSql & " M_店舗.表示店舗CD = WK_TBL.店舗CD AND "
		xSql = xSql & " M_店舗.ﾛｸﾞｵﾝ企業CD = " & apstrKigyoCd
		'SVR時は、ﾛｸﾞｵﾝﾕｰｻﾞIDも条件に含む
		If CInt(apintFcKbn) = 3 Then
			xSql = xSql & " AND M_店舗.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
		End If
	
		'ORDER BY
		xSql = xSql & " ORDER BY "
		Select Case CInt(apintFcKbn)
			'ｻﾞｰ・SVR時は自企業優先
			Case "2", "3"
				xSql = xSql & " CASE WHEN 企業CD = " & apstrKigyoCd & " THEN 0 ELSE 企業CD END,店舗CD"
			Case Else
				xSql = xSql & " 企業CD,店舗CD"
		End Select

		'SQL実行
		xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,False)
		Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			asErrorHTML(SQL_NG)	
			Exit Function	
		Case SQL_DATA_NONE
			asErrorHTML(SQL_DATA_NONE)	
			Exit Function
		End Select

		If CStr(apstrSelectTenpoCd) = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			apMeisaiKigyoCd = Right("00000000" & apstrSelTenpoData(2,0), 8)
			apMeisaiTenpoCd = Right("00000" & apstrSelTenpoData(0,0), 5)
			apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
		End If
	
		'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得(総合計の場合以外)
		If (CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2) Then
			If apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
				If Not(afGetKigyoNm(left(apstrSelectTenpoCd, 8))) Then
					Exit Function
				End If
			Else
				If Request("selKigyoList") = "0" Then
					apstrDispKigyoNm = ""
				Else
					If Not(afGetKigyoNm(Right("00000000" & xSelKigyo, 8))) Then
						Exit Function
					End If
				End If
			End If
		End If
	End If
	
	afGetTenpoData = True
End Function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = False
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	
	'SQL実行
	Select Case cfGetSearchData(xSql,apstrDispKigyoNm,False)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End Select

	afGetKigyoNm = True
End Function
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名      : Sub asErrorHTML
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : xErrCd : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ(IN)
'*  備考        :
'*  更新履歴    : Rev 11.7.14  新規作成 by 池松
'*              : Rev 16.3.7   エラーメッセージ対応 by 吉村
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case xErrCd
		Case SQL_DATA_NONE
			'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case SQL_DATA_DEL
			'「"ユーザによりデータが削除されています<br>検索をやり直してください"」
			xMsg = MSG_ERR002
		Case 3
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
			xMsg = MSG_ERR018
		Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
			'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>（中略）<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
			xMsg = MSG_ERR001
		Case ELSE
			'「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスクまでご連絡ください。」
			xMsg = MSG_ERR057
	End Select
	
	If CInt(xErrCd)<>SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSysDate)
		End If
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'HTML作成
	'明細表示時、かつ検索ﾃﾞｰﾀ無しの場合のみ検索条件部を表示する
	if apHeaderDispFlg = True Then %>
		<form name="frmMeisai">
<%		Call asMakeKensakuInfoHTML(SQL_DATA_NONE)
	else %>
		<form name="frmMeisaiErr">
<%	end if %>
    <br>
	<table height="50px" width="820px">
	<tr align="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
	</table>
  </form>
  
<!-- 詳細分析ﾎﾞﾀﾝを表示する(ﾃﾞｰﾀ無し時のみ) -->
<% If CInt(xErrCd)=SQL_DATA_NONE and apintEditFlg = P_CON_HYOJI_KENSAKU Then %>
		<script language="javascript">
		<!--
			asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			
			// 選択されている店舗CDをfrmKensakuに移送
			frmKensaku.hidSelKigyoCd.value = '<%=apMeisaiKigyoCd%>';
			frmKensaku.hidSelTenpoCd.value = '<%=apMeisaiTenpoCd%>';
			// 検索条件Cookie保存
			asjSetCookieForPageMove();
		-->
		</script>
<%	End If 
End Sub
%>