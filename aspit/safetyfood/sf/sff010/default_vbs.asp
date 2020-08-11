<!-- Rev 20.7.23 default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : default_vbs.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev11.10.11 新規作成 by 土井
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(ﾀｲﾄﾙ取得部分の修正) by 藤本 
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 17.11.27 アクセスログ登録処理を追加のため、変数(xstrGamenmei)追加 by 矢俣
'*              : Rev 20.7.23  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	'■変数宣言
	Dim agintDefault_ErrCd			'エラーコード
	Dim agstrSessionID				'セッションID
	Dim agstrDefault_WorkDateTime	'ワーク日時
	Dim agstrBaseDate				'基準日
	Dim agstrJICode					'JIコード
	Dim agstrGroupCd				'グループコード
	Dim agstrKaikeiUnit				'会計単位
	Dim agintPatternID				'パターンID
	Dim agintDataCategory			'データカテゴリ（商品情報orITF情報or・・・）
	Dim agintKomokuCategory			'項目カテゴリ（基本属性or営業属性or・・・）
	Dim agintKomokuCategoryIndex	'項目カテゴリインデックス
	Dim agstrProgramGroupOutFlg		'プログラム遷移によるグループ外判断ﾌﾗｸﾞ (0 or '':国分ｸﾞﾙｰﾌﾟ 1:国分ｸﾞﾙｰﾌﾟ外)

	Dim agintDefault_ShoriMode		'処理モード (0:抽出条件入力画面 1:検索実行時 2:明細表示時)
	Dim apJyoken_JyokenId			'登録条件ID
    Dim xstrGamenmei                '画面名(L_アクセスログ登録用)
	'agintDefault_ShoriMode = 9

	'セッションの値設定
	Call cfSessionSet_sf
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Response.End()
	End If
	
	'初期処理を実行
	Call asInitialize()
	
	'HTMLを作成
	Call asCreateDefaultHtml()
	
%>

<%
Sub asInitialize()
'************************************************************************
'*  関数名		: Sub asInitialize()
'*  機能概要	: 初期処理を実行
'*  引数		: 
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(ﾀｲﾄﾙ取得部分の修正) by 藤本 
'*              : Rev 17.11.27 アクセスログ登録処理を追加 by 矢俣
'*              : Rev 20.7.23  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIndex
    Dim xstrCategoryName

	'--------------------------------------------------
	' 共通変数の初期化
	'--------------------------------------------------
	'エラーコード
	agintDefault_ErrCd = 0
	'セッションID
	agstrSessionID = Session.SessionID
	If Trim(CStr(Request("hidSessionID"))) <> "" Then
		agstrSessionID = Trim(CStr(Request("hidSessionID")))
	End If
	'ワーク作成日時
	agstrDefault_WorkDateTime = cfSetDatetime()
	If Trim(CStr(Request("hidWorkDateTime"))) <> "" Then
		agstrDefault_WorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	End If
	'基準日
	agstrBaseDate = Left(cfSetDatetime(), 10)
	If Trim(CStr(Request("hidBaseDate"))) <> "" Then
		agstrBaseDate = Trim(CStr(Request("hidBaseDate")))
	End If
	'JIコード
	agstrJICode = "0"
	If Trim(CStr(Request("hidJICode"))) <> "" Then
		agstrJICode = Trim(CStr(Request("hidJICode")))
	End If
	'会計単位
	agstrKaikeiUnit = ""
	If Trim(CStr(Request("hidKaikeiUnit"))) <> "" Then
		agstrKaikeiUnit = Trim(CStr(Request("hidKaikeiUnit")))
	End If
	'グループコード
	agstrGroupCd = ""
	If Trim(CStr(Request("hidGroupCd"))) <> "" Then
		agstrGroupCd = Trim(CStr(Request("hidGroupCd")))
	End If
	'プログラム
	agstrProgramGroupOutFlg = ""
	If Trim(CStr(Request("hidProgramGroupOutFlg"))) <> "" Then
		agstrProgramGroupOutFlg = Trim(CStr(Request("hidProgramGroupOutFlg")))
	End If

	'--------------------------------------------------
	' DB接続（SQLServer2008）
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		agintDefault_ErrCd = 99
		Exit Sub
	End If


	'--------------------------------------------------
	' グループコードを取得
	'--------------------------------------------------
	If agstrKaikeiUnit = "" Then
		'引継ぎ会計単位が無い場合はユーザの所属会計単位を取得しておく
		agstrKaikeiUnit = afGetUserKaikeiUnit()
	End If
	If agstrGroupCd = "" Then
		'引継ぎグループコードがない場合、取得済みの会計単位からグループコードを取得
		agstrGroupCd = afGetGroupCd()
	End If


	'--------------------------------------------------
	' 初期表示時
	'--------------------------------------------------
	If CStr(Request("hidInitFlg")) <> "1" Then
		If Trim(CStr(Request("hidJICode"))) <> "" Then
		'JIコード指定で呼び出されたときは、ワークを作成する
			If Trim(CStr(Request("hidWorkDateTime"))) = "" Then
				'ランキングからの呼び出し
			    Call asCreateWorkData()
			Else
				'商品データ照会からの呼び出し
				Call asUpdateWorkData()
			End If
		Else
		'データ照会から複数指定で呼び出されたときは、出力順を更新する
			Call asUpdateWorkData2()		
		End If
	End If


	'--------------------------------------------------
	' 画面表示前処理実行その１（マスタデータ取得）
	'--------------------------------------------------
	'出力パターン取得
	If Not afInitialize_CommandBtn() Then 
		Call cfCloseDatabase
		Exit Sub
	End If
	'データカテゴリセット
	If Trim(CStr(Request("hidDataCategory"))) <> "" Then
		agintDataCategory = CInt(Trim(CStr(Request("hidDataCategory"))))
	Else
		'引数空の場合、初期表示と判断し取得データの先頭をセット
		agintDataCategory = CInt(Trim(CStr(apCommand_BtnTbl(P_DATACATEGORY ,0))))
	End If
	'パターンIDセット
	agintPatternID = CInt(Trim(CStr(apCommand_BtnTbl(P_PATTERNID ,0))))
	'出力パターンカテゴリ情報取得
	If Not afInitialize_CommandCategory(agintPatternID, agintDataCategory) Then 
		Call cfCloseDatabase
		Exit Sub
	End If
	'項目カテゴリセット
	If Not (Trim(CStr(Request("hidKomokuCategory"))) = "" Or Trim(CStr(Request("hidKomokuCategory"))) = "0") Then
		agintKomokuCategory = CInt(Trim(CStr(Request("hidKomokuCategory"))))
		For xIndex = 0 to apCommand_CategoryCnt -1
			If agintKomokuCategory = CInt(Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY, xIndex)))) Then
				agintKomokuCategoryIndex = xIndex
				Exit For
			End If
		Next
	Else
		'引数空or0の場合、初期表示と判断し取得データの先頭をセット
		agintKomokuCategory = CInt(Trim(CStr(apCommand_CategoryTbl(P_KOMOKU_CATEGORY ,0))))
		agintKomokuCategoryIndex = 0
	End If
	'タイトルセット
	apTitle = P_CON_TITLE_SFF010


	'--------------------------------------------------
	' 画面表示前処理実行その２（表示データ取得）
	'--------------------------------------------------
	If Not afInitialize_Meisai() Then 
		Call cfCloseDatabase
		Exit Sub
	End If		

	'--------------------------------------------------
	' 初期表示時のみアクセス履歴登録
	'--------------------------------------------------
	If CStr(Request("hidInitFlg")) <> "1" Then
		'登録でエラーになったとしても画面上はエラー表示なしとする(ログのみ出力)
		Call asRegistAccessShohin()
	End If

   	'--------------------------------------------------------
	' L_アクセスログ登録
	'--------------------------------------------------------
     xstrGamenmei = "商品情報詳細"

    '(初期表示以外(基本属性or酒類属性or‥)の場合)
    If agintKomokuCategory <> 0 Then    
	'◇ L_アクセスログ登録項目のパターン名取得
        If Not afGetCategoryName(agintKomokuCategory,xstrCategoryName) Then
            Call cfCloseDatabase
            Exit Sub
        End If
        xstrGamenmei = xstrGamenmei & "_" & xstrCategoryName
    END If
    '◇ L_アクセスログ登録
    If Not afInsert_AccessLog(xstrGamenmei,"表示","")Then
        Call cfCloseDatabase
        Exit Sub
    End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名		: Sub asCreateDefaultHtml()
'*  機能概要	: 初期表示画面のHTML作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'               : Rev13.09.18 デフォルト画面対応 by 内田
'*              : Rev 17.11.27 アクセスログ登録処理を追加 by 矢俣 
'************************************************************************
%>
<html xmlns:v="urn:schemas-microsoft-com:vml">
<head>
<style>
v\:* { behavior: url(#default#VML); }
</style><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csSetCookie()
Call csGetCookie()
'表示画面別のヘッダファイル
If agintDefault_ErrCd = 0 Then
	Call asCreateJavascriptHtml()
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= SF_CSS%>">
<link rel="StyleSheet" type="text/css" href="../sff010/ss_sff010.css?20131213">
<!-- デフォルト画面のみ印刷用CSSを用意-->
<% If CInt(Trim(CStr(apCommand_CategoryTbl(P_SPECIAL_LAYOUT, agintKomokuCategoryIndex)))) = 1 Then %>
	<link rel="StyleSheet" type="text/css" href="../sff010/ss_sff010_print.css?20131213" media="print">
<% End If %>

<script type="text/javascript" src="../sff050/ajax.js">
<!--
history.forward();
//-->
</script>
<title>商品明細</title>
</head>
<body>

<div class="divHeader">
	<table>
	<tr height="80px" class="Command_Row">
		<td>
			<%'コマンド画面%>
			<div class="divCommand">
			<!--#INCLUDE FILE="../sff010/command_html.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
			<!--#INCLUDE FILE="../sff010/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>

<div class="divMain">
	<input type="hidden" id="idGamenmei" value="<%= xstrGamenmei %>">
	
	<%
	If agintDefault_ErrCd = 0 Then
		'画面表示
		Call asCreateHtml_Meisai()
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../sff010/error.asp"-->
		<%
	End If
	%>

</div>

<%'共通使用div読込み用%>
<%Call csCommonDivHtml()%>

</body>
</html>
<%
End Sub

Function afGetCategoryName(vCategoryNum,vCategoryName)
'************************************************************************
'*  関数名		: Function afGetCategoryName() 
'*  機能概要	: 項目カテゴリから項目カテゴリ名称を取得する
'*  引数		: vCategoryIdx  : 項目カテゴリ
'*                vCategoryName : 項目カテゴリ名称
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴    : Rev 17.11.27 新規作成 by 矢俣
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList

    afGetCategoryName = False

   Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 項目カテゴリ名称"
    xSql = xSql & " FROM "
    xSql = xSql & " MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ"
    xSql = xSql & " WHERE "
    xSql = xSql & " 項目カテゴリ = ?"
	Call xParameterList.AddNumeric(vCategoryNum, 1,0)	'テンプレートID:Numeric (1,0)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetCategoryName(default_vbs.asp)")
    Select Case xDBResult.Code
        Case SQL_SUCCESS
             vCategoryName = xDBResult.FirstData
		Case SQL_NG
			agintDefault_ErrCd = 99
			Exit Function
    End Select
	Set xParameterList = Nothing 
          
    afGetCategoryName = True

End Function
%>
