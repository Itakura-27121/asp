<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  機能概要	: 出荷単価変更対象の一覧表示
'*  備考		:
'*  更新履歴	: 2004/01/15 Rev 001 版数を001とする  by toho大森
'*				: 2004/02/13 Rev 4.2.13   操作監視履歴作成処理追加  by toho大森
'*				: 2005/02/05 Rev 5.2.5    レスポンス改善(第一弾) by 山村
'*				: 2005/09/28 Rev 5.9.28   レスポンス改善(第２弾) by 山村
'*				: 2006/10/02 Rev 6.10.2   伝票制御機能追加 by T.Yoshimura
'*				: 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'*				: 2011/04/28 Rev 11.4.20  CK在庫対応(ﾏｽﾀ単価反映機能追加) by 江﨑
'*  　　　　    : Rev 11.10.23 VM_企業店舗食材の廃止 BY 鈴木
'*  　　　　    : Rev 18.4.27  レスポンス対応 BY 鈴木
'*              : Rev 18.9.14 No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 23.9.28 【保守対応】「出荷単価一括変更」画面にて検索後データベースエラー(help-10171)  by 末永
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 鈴木
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>出荷単価一括変更</title>
</head>

<script Language="JavaScript">
<!--

history.forward(); 

//更新実行中のコマンド画面の変更処理(検索データ有り) → 検索・更新ボタン使用不可
function CommandWait()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
}
//検索実行後のコマンド画面の変更処理(検索データ有り) → 検索・更新ボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidTaisyou=<%=Request("hidTaisyou")%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し) → 検索ボタン使用可能・更新ボタン使用不可
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraTitle.document.frmKensaku.hidTanChgFlg.value = 0
}
//-->
</script>

<%
Const USE_TIMER = False	'性能調査有効フラグ
'グローバル定数定義
Const STATE_UPDATE_END	= 0		'正常終了
Const STATE_UPDATE_NONE	= 1		'正常終了(対象なし)
Const STATE_UPDATE_END2	= 2		'正常終了(更新対象外データあり)
Const STATE_UPDATE_WAIT	= 10	'処理実行中
Const STATE_UPDATE_ERR	= 99	'異常終了

Const SQL_TIMEOUT_SPECIAL = 360 'タイムアウト秒数(タイムアウト延長対応分)

'グローバルSession変数定義
Dim agstrUserId			'ユーザID

'グローバルRequest変数定義
Dim agintKigyoCd		'企業CD(me)
Dim agintTenpoCd		'店舗CD(me)
Dim agintHyoujiKensu	'表示件数
Dim aglngSelectKigyo	'選択企業CD

'グローバル変数定義
Dim agintDenpyoSeigyoKubun	'伝票制御区分
Dim agstrSystemDate		'システム日付
Dim agstrCreateDateTime	'ワーク作成日時（検索用キー）
Dim agstrDate			'納品日
Dim agintTaisyou		'対象(相場品一覧 or 食材単品)
Dim aglngShokuzaiCd		'食材CD
Dim agintKensu			'表示中ページの明細件数
Dim agRcdNumber			'検索開始レコード位置(IN/OUT)
Dim agintPhase			'フェイズ
Dim agintKousin         '更新内容の確認【0:更新、1:ﾏｽﾀ単価更新】

Dim agWorkResult		'ワークデータ検索結果戻り値
Dim agWorkCount			'ワークデータレコード数(OUT)
Dim agWorkData()		'検索結果
Dim agintSyoriResult	'更新処理ステータス
Dim agEnableButtons
	agEnableButtons = "<script language=""javascript"">" & vbCRLF
	agEnableButtons = agEnableButtons & "<!--" & vbCRLF
	agEnableButtons = agEnableButtons & "CommandRedrawNone()" & vbCRLF
	agEnableButtons = agEnableButtons & "//-->" & vbCRLF
	agEnableButtons = agEnableButtons & "</script>" & vbCRLF
	
	'メイン
	Call asTimerHtmlCommentStart
	Call asMain
	Call asTimerHtmlCommentEnd	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*              : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
Dim xSql

	'┌───────────────────────────────────────┐
	'│処理フロー																	 │
	'│①検索適合データ表示 ＞ 次処理：②or③or①									 │
	'│　1.検索条件入力 → 2.チェック → 3.ワークデータ生成 → 4.取得データ表示		 │
	'│②変更単価メンテ(改ページ) ＞ 次処理：③or②or①								 │
	'│　1.変更単価入力 → 2.改ページボタン押下 → 3.チェック(通常品の単価) →		 │
	'│　4.ワーク更新																 │
	'│③変更単価メンテ(更新バッチ起動) ＞ 次処理：④								 │
	'│　1.変更単価入力 → 2.更新ボタン押下 → 3.チェック(通常品の単価) →			 │
	'│　4.ワーク更新 → 5.ステータスデータ更新(登録) → 6.バッチ起動				 │
	'│④更新バッチ(ステータスデータ)監視 ＞ 次処理：④or終了or①					 │
	'│　1.ステータスデータ監視(取得ループ) → 2.処理結果表示						 │
	'│　※1.はステータスが変わるまで再描画(POST)の繰返し							 │
	'└───────────────────────────────────────┘
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	asTimeCheckPoint("セッションチェック後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	'システム日付
	agstrSystemDate = cfSetDatetime()
	'ユーザID
	agstrUserId = Session("LogonID")
	'企業CDセット(仕入先CD)
	agintKigyoCd = Request("hidKigyoCd")
	'店舗CDセット(仕入先営業所CD)
	agintTenpoCd = Request("hidTenpoCd")
	'表示件数
	agintHyoujiKensu = Request("selKensu")
	'出荷先企業CDセット
	aglngSelectKigyo = Request("hidselKigyo")
	'納品日セット
	agstrDate = Request("hidDate")
	'対象(相場品一覧 or 食材単品)
	agintTaisyou = Request("hidTaisyou")
	'食材検索にて選択した食材CD
	aglngShokuzaiCd = Request("hidShokuzaiCd")
	'表示中ページの明細件数
	agintKensu = Request("hidKensu")
	'ワーク作成日時（検索用キー：初回のワーク作成時以外はPOSTデータから取得）
	agstrCreateDateTime = Request("hidNowYMDHNS")
	If agstrCreateDateTime="" Then
		agstrCreateDateTime = cfSetDatetime()
	End If
	'フェイズ
	agintPhase  = CInt(Request("hidPhase"))
	'更新内容の引渡し
	agintKousin = Request("hidMst")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	asTimeCheckPoint("データベース接続後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．フェーズ毎の処理分岐
	Select Case agintPhase
	Case 0
		'@@@@@@@@@@@@@@@@@@@@@@ 初回時(検索実行)
		' 操作監視履歴(開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,agstrSystemDate)
		End If
		' M_企業仕入先より、伝票制御区分を取得
		asTimeCheckPoint("afGetSettei前")
		If Not(afGetSettei) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		' WJ_出荷単価一括更新へのINSERT
		asTimeCheckPoint("afGetSettei後")
		If Not(afCreateWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		asTimeCheckPoint("afCreateWkData後")
		' WJ_出荷単価一括更新のSELECT
		If Not(afGetWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		asTimeCheckPoint("afGetWkData後")
		' 操作監視履歴(終了)
		if PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,agstrSystemDate)
		End If
	Case 1
		'@@@@@@@@@@@@@@@@@@@@@@ 改ページ時
		' 操作監視履歴(開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,agstrSystemDate)
		End If
		' M_企業仕入先より、伝票制御区分を取得
		If Not(afGetSettei) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		' WJ_出荷単価一括更新のUPDATE
		If Not(afUpdateWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		' WJ_出荷単価一括更新のSELECT
		If Not(afGetWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		' 操作監視履歴(終了)
		if PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,agstrSystemDate)
		End If
	Case 2
		'@@@@@@@@@@@@@@@@@@@@@@ 更新押下時
		' 操作監視履歴(開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,agstrSystemDate)
		End If
		' WJ_出荷単価一括更新のUPDATE
		If Not(afUpdateWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		'ワークテーブル一括(重複区分ONデータ空白)更新
		if agintKousin = 0 then
		If Not(afUpdateWkDataNull) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		end if
		'出荷単価一括変更EXE実行
		If Not(afExecTankaIkkatsuHenkou) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		'処理待ち合わせ用ステータス取得
		If Not(afGetStatus) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If
		' 操作監視履歴(終了)
		if PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,agstrSystemDate)
		End If
	Case 3
		'@@@@@@@@@@@@@@@@@@@@@@ 更新押下後 → ステータス確認中
		'処理待ち合わせ用ステータス取得
		If Not(afGetStatus) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End Select
	asTimeCheckPoint("フェイズ処理後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	asTimeCheckPoint("DB接続解除後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．HTML文作成
	Select Case agintPhase
	Case 0,1	'初回時(検索実行),改ページ時
		Call asEditHTML
	Case 2,3	'更新押下時,更新押下後 → ステータス確認中
		If CInt(agintSyoriResult) = STATE_UPDATE_WAIT Then
			'待ち合わせHTML文作成
			Call asWaitGetShoridata
		Else
			'更新処理終了（正常終了or異常終了）
			Call asDisplayMsg(CInt(agintSyoriResult))
		End If
	End Select
	asTimeCheckPoint("HTML文作成後")
	
End Sub


Function afGetSettei
'************************************************************************
'*  関数名      : Function afGetSettei()
'*  版数        : 001
'*  機能概要    : M_企業仕入先より、伝票制御区分を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*  　　　　    : 2011/04/28 Rev 11.4.20 ﾏｽﾀ単価自動反映区分を取得 BY 江﨑
'************************************************************************
	Dim xSql			'SQL文
	Dim xResult
	
	afGetSettei = False
	
	'SQL文
	xSql = "SELECT 伝票制御区分,ﾏｽﾀ単価自動反映区分 FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & " AND 仕入先CD=" & agintKigyoCd
	Select Case cfGetSearchData(xSql,xResult,False)
		Case SQL_NG
			Response.Write vbCRLF & "<!--" & xSql & "-->"
			Call asDisplayMsg(1001)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し処理⇒規定値使用
			agintDenpyoSeigyoKubun = 0
		Case SQL_SUCCESS
			agintDenpyoSeigyoKubun = CInt(xResult)
	End Select
	
	afGetSettei = True
	
End Function


Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_出荷単価一括更新のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*  　　　　    : 2011/04/28 Rev 11.4.20 ﾏｽﾀ単価を取得 BY 江﨑
'************************************************************************
	Dim xSql			'SQL文
	Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = False
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	If xPageHoukou = "" Then
		xPageHoukou = 0	'初回
	End If
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 相場品区分"
	xSql = xSql & "     , 前回単価"
	xSql = xSql & "     , 今回単価"
	xSql = xSql & "     , 単価"
	xSql = xSql & "     , 行数"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 本部旧売価"
	xSql = xSql & "     , 本部新売価"
	xSql = xSql & "     , 前回本部旧売価"
	xSql = xSql & "     , 前回本部新売価"
	xSql = xSql & "     , 業者本部旧売価"
	xSql = xSql & "     , 業者本部新売価"
	xSql = xSql & "     , 業者前回本部旧売価"
	xSql = xSql & "     , 業者前回本部新売価"
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 前回単価重複区分"
	xSql = xSql & "     , 今回単価重複区分"
	xSql = xSql & "     , ﾏｽﾀ単価"
	xSql = xSql & "  FROM WJ_出荷単価一括更新"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時='" & agstrCreateDateTime & "'"
	'検索実行
	agWorkResult = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),agRcdNumber,agWorkCount,agWorkData,False)
	Select Case agWorkResult
		Case SQL_NG
			Response.Write vbCRLF & "<!--" & xSql & "-->"
			Call asDisplayMsg(1001)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理,他ユーザからのデータ削除時の処理
			'検索データ総数設定
			Call asDisplayMsg(2001)
			Exit Function
	End Select
	
	afGetWkData = True
	
End Function


Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  機能概要    : ワークテーブルWJ_出荷単価一括更新の作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2   伝票制御機能追加 by T.Yoshimura
'*				: 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'*  　　　　    : 2011/04/28 Rev 11.4.20  ﾏｽﾀ単価をWJ_出荷単価一括更新に追加 BY 江﨑
'*              : Rev 18.9.14 No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 23.9.28 【保守対応】「出荷単価一括変更」画面にて検索後データベースエラー(help-10171)  by 末永
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 鈴木
'************************************************************************
Dim xSql			'SQL文
Dim xWorkSubQuery   '[WJ_出荷単価一括更新_TMP_売上伝票] 抽出サブクエリ
Dim xstrTemp
Dim xWshNetwork
Dim xTimeoutExtensionFlg 'タイムアウト延長フラグ
	
	afCreateWkData = False

    'サーバー名取得用
    Set xWshNetwork = CreateObject("WScript.Network")
	
    '--------------------------------------------------------------------------------
    '
    ' ■ レスポンス改善のため、必要な売上伝票のデータを [WJ_出荷単価一括更新_TMP_売上伝票] に登録する
    '
    '--------------------------------------------------------------------------------
    'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WJ_出荷単価一括更新_TMP_売上伝票] "
    xSql = xSql & "     ( [作成日時] "
    xSql = xSql & "      ,[SESSIONID] "
    xSql = xSql & "      ,[ｻｰﾊﾞｰ名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[企業伝票番号] "
    xSql = xSql & "      ,[行番号] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[仕入先CD] "
    xSql = xSql & "      ,[発注日] "
    xSql = xSql & "      ,[出荷日] "
    xSql = xSql & "      ,[仕入先営業所CD] "
    xSql = xSql & "      ,[企業食材CD] "
    xSql = xSql & "      ,[業者食材CD] "
    xSql = xSql & "      ,[売上単価] "
    xSql = xSql & "      ,[業者食材名称] "
    xSql = xSql & "      ,[規格] "
    xSql = xSql & "      ,[相場品区分] "
    xSql = xSql & "      ,[本部旧売価] "
    xSql = xSql & "      ,[本部新売価] "
    xSql = xSql & "      ,[前回本部旧売価] "
    xSql = xSql & "      ,[前回本部新売価] "
    xSql = xSql & "      ,[業者本部旧売価] "
    xSql = xSql & "      ,[業者本部新売価] "
    xSql = xSql & "      ,[業者前回本部旧売価] "
    xSql = xSql & "      ,[業者前回本部新売価] "
    xSql = xSql & "      ,[ﾏｽﾀ単価] "
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & agstrCreateDateTime & "' AS [作成日時] "
    xSql = xSql & "      ,'" & Session.SessionID & "' AS [SESSIONID] "
    xSql = xSql & "      ,'" & xWshNetwork.ComputerName & "' AS [ｻｰﾊﾞｰ名] "
    xSql = xSql & "      ,HF.[企業CD] "
    xSql = xSql & "      ,HF.[企業伝票番号] "
    xSql = xSql & "      ,MF.[行番号] "
    xSql = xSql & "      ,HF.[店舗CD] "
    xSql = xSql & "      ,HF.[仕入先CD] "
    xSql = xSql & "      ,HF.[発注日] "
    xSql = xSql & "      ,HF.[出荷日] "
    xSql = xSql & "      ,HF.[仕入先営業所CD] "
    xSql = xSql & "      ,MF.[企業食材CD] "
    xSql = xSql & "      ,MF.[業者食材CD] "
    xSql = xSql & "      ,MF.[売上単価] "
    xSql = xSql & "      ,VM.業者食材名称 "
    xSql = xSql & "      ,VM.規格 "
    xSql = xSql & "      ,VM.相場品区分 "
    xSql = xSql & "      ,VM.本部旧売価 "
    xSql = xSql & "      ,VM.本部新売価 "
    xSql = xSql & "      ,VM.前回本部旧売価 "
    xSql = xSql & "      ,VM.前回本部新売価 "
    xSql = xSql & "      ,VM.業者本部旧売価 "
    xSql = xSql & "      ,VM.業者本部新売価 "
    xSql = xSql & "      ,VM.業者前回本部旧売価 "
    xSql = xSql & "      ,VM.業者前回本部新売価 "
    xSql = xSql & "      ,CASE WHEN VM.新単価開始日 > '" & agstrDate & "' "
    xSql = xSql & "            THEN VM.本部旧売価 "
    xSql = xSql & "            ELSE VM.本部新売価 "
    xSql = xSql & "        END AS ﾏｽﾀ単価 "
    xSql = xSql & "  FROM [S_売上伝票HF] AS HF WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [S_売上伝票MF] AS MF WITH(NOLOCK) "
    xSql = xSql & "    ON MF.[企業CD]       = HF.[企業CD] "
    xSql = xSql & "   AND MF.[企業伝票番号] = HF.[企業伝票番号] "
    xSql = xSql & "  LEFT JOIN [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK) "
    xSql = xSql & "    ON [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD]       = HF.[企業CD] "
    xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = HF.[企業伝票番号] "
    xSql = xSql & "  LEFT LOOP JOIN "
	xSql = xSql & "       (SELECT * "
	xSql = xSql & "          FROM VM_店舗使用食材一覧 WITH(NOLOCK) "
	xSql = xSql & "         WHERE 企業CD = " & aglngSelectKigyo
	xSql = xSql & "           AND 開始日 <= '" & agstrDate & "' "
	xSql = xSql & "           AND 終了日 > '" & agstrDate & "' "
	xSql = xSql & "       ) AS VM "
	xSql = xSql & "    ON HF.企業CD     = VM.企業CD "
	xSql = xSql & "   AND HF.店舗CD     = VM.店舗CD "
	xSql = xSql & "   AND MF.企業食材CD = VM.企業食材CD "
	xSql = xSql & "   AND HF.仕入先CD   = VM.仕入先CD "
    xSql = xSql & " WHERE HF.[企業CD]         = "& aglngSelectKigyo
	xSql = xSql & "   AND HF.[仕入先CD]       = "& agintKigyoCd
    xSql = xSql & "   AND HF.[仕入先営業所CD] = "& agintTenpoCd
    xSql = xSql & "   AND HF.[出荷日]         = '"& agstrDate &"' "
    xSql = xSql & "   AND IsNull([S_ﾄｰﾎｰ発注伝票付加情報HF].[伝票種別], 0) <> 3" 'ﾄｰﾎｰのﾘﾍﾞｰﾄ伝票は抽出対象外とする
	
	If Not(cfExecSql(xSql)) Then
		Call csOutputLogTxt(err.number, "afCreateWkData(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(1002)
		Exit Function
	End If

    '--------------------------------------------------------------------------------
    '
    ' ■ WJ_出荷単価一括更新 の登録
    '
    '--------------------------------------------------------------------------------
    '@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ [WJ_出荷単価一括更新_TMP_売上伝票] 抽出サブクエリ
    xWorkSubQuery = ""
    xWorkSubQuery = xWorkSubQuery & " SELECT * FROM [WJ_出荷単価一括更新_TMP_売上伝票] WITH(NOLOCK) "
    xWorkSubQuery = xWorkSubQuery & "  WHERE [作成日時]  = '" & agstrCreateDateTime & "' "
    xWorkSubQuery = xWorkSubQuery & "    AND [SESSIONID] = '" & Session.SessionID & "' "
    xWorkSubQuery = xWorkSubQuery & "    AND [ｻｰﾊﾞｰ名]   = '" & xWshNetwork.ComputerName & "' "

    'SQL文
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ INSERT対象
	xSql = ""
	xSql = xSql & "INSERT INTO WJ_出荷単価一括更新"
	xSql = xSql & "     ( 作成日時"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 相場品区分"
	xSql = xSql & "     , 前回単価"
	xSql = xSql & "     , 今回単価"
	xSql = xSql & "     , 行数"
	xSql = xSql & "     , 本部旧売価"
	xSql = xSql & "     , 本部新売価"
	xSql = xSql & "     , 前回本部旧売価"
	xSql = xSql & "     , 前回本部新売価"
	xSql = xSql & "     , 業者本部旧売価"
	xSql = xSql & "     , 業者本部新売価"
	xSql = xSql & "     , 業者前回本部旧売価"
	xSql = xSql & "     , 業者前回本部新売価"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , ﾏｽﾀ単価"
	xSql = xSql & "     ) "
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ SELECT対象
	xSql = xSql & "SELECT 作成日時"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , W_大集計.企業CD"
	xSql = xSql & "     , W_大集計.仕入先CD"
	xSql = xSql & "     , MAX(納品日) AS 納品日"
	xSql = xSql & "     , W_大集計.企業食材CD"
	xSql = xSql & "     , W_大集計.業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 相場品区分"
	xSql = xSql & "     , MAX(前回単価) AS 前回単価"
	xSql = xSql & "     , MAX(今回単価) AS 今回単価"
	xSql = xSql & "     , SUM(行数) AS 行数"
	xSql = xSql & "     , 本部旧売価"
	xSql = xSql & "     , 本部新売価"
	xSql = xSql & "     , 前回本部旧売価"
	xSql = xSql & "     , 前回本部新売価"
	xSql = xSql & "     , 業者本部旧売価"
	xSql = xSql & "     , 業者本部新売価"
	xSql = xSql & "     , 業者前回本部旧売価"
	xSql = xSql & "     , 業者前回本部新売価"
	xSql = xSql & "     , W_大集計.仕入先営業所CD"
	xSql = xSql & "     , ﾏｽﾀ単価"
	'                FROM対象（最外⇒W_大集計[1]）
	xSql = xSql & "  FROM ("
	'                      SELECT対象１（W_大集計[1]）
	xSql = xSql & "        SELECT 作成日時"
	xSql = xSql & "             , SESSIONID"
	xSql = xSql & "             , W_売価.企業CD"
	xSql = xSql & "             , W_売価.仕入先CD"
	xSql = xSql & "             , MAX(納品日) AS 納品日"
	xSql = xSql & "             , W_売価.企業食材CD"
	xSql = xSql & "             , W_売価.業者食材CD"
	xSql = xSql & "             , 業者食材名称"
	xSql = xSql & "             , 規格"
	xSql = xSql & "             , 相場品区分"
	xSql = xSql & "             , 前回単価"
	xSql = xSql & "             , 今回単価"
	xSql = xSql & "             , 行数"
	xSql = xSql & "             , 本部旧売価"
	xSql = xSql & "             , 本部新売価"
	xSql = xSql & "             , 前回本部旧売価"
	xSql = xSql & "             , 前回本部新売価"
	xSql = xSql & "             , 業者本部旧売価"
	xSql = xSql & "             , 業者本部新売価"
	xSql = xSql & "             , 業者前回本部旧売価"
	xSql = xSql & "             , 業者前回本部新売価"
	xSql = xSql & "             , W_売価.仕入先営業所CD"
	xSql = xSql & "             , W_売価.ﾏｽﾀ単価"
	'                            W_大集計[1]のFROM対象（W_大集計⇒W_売価）
	xSql = xSql & "         FROM ("
	'@@@@@@@@@@@@@@@@@@@@@@@ SELECT対象２（W_売価）
	xSql = xSql & "               SELECT WK.作成日時"
    xSql = xSql & "                    , WK.SESSIONID"
	xSql = xSql & "                    , WK.企業CD"
    xSql = xSql & "                    , WK.仕入先CD"
    xSql = xSql & "                    , WK.出荷日 AS 納品日"
	xSql = xSql & "                    , WK.企業食材CD"
    xSql = xSql & "                    , WK.業者食材CD"
	xSql = xSql & "                    , WK.業者食材名称"
	xSql = xSql & "                    , WK.規格"
	xSql = xSql & "                    , WK.相場品区分"
	xSql = xSql & "                    , WK.本部旧売価"
	xSql = xSql & "                    , WK.本部新売価"
	xSql = xSql & "                    , WK.前回本部旧売価"
	xSql = xSql & "                    , WK.前回本部新売価"
	xSql = xSql & "                    , WK.業者本部旧売価"
	xSql = xSql & "                    , WK.業者本部新売価"
	xSql = xSql & "                    , WK.業者前回本部旧売価"
	xSql = xSql & "                    , WK.業者前回本部新売価"
	xSql = xSql & "                    , WK.仕入先営業所CD"
	xSql = xSql & "                    , WK.ﾏｽﾀ単価"
	'                                    W_売価のFROM対象（W_売価⇒S_売上伝票HF、S_売上伝票MF、VM、条件用）
	xSql = xSql & "                 FROM (" & xWorkSubQuery & ") AS WK "
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                 LEFT JOIN"
		xSql = xSql & "                      (SELECT 企業CD"
		xSql = xSql & "                            , 企業伝票番号"
		xSql = xSql & "                         FROM S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "                        WHERE 企業CD = " & aglngSelectKigyo
		xSql = xSql & "                      ) AS S_仕入伝票HF"
		xSql = xSql & "                   ON S_仕入伝票HF.企業CD = WK.企業CD"
		xSql = xSql & "                  AND S_仕入伝票HF.企業伝票番号 = WK.企業伝票番号"
	End If
	'                              W_売価のWHERE条件
	If agintTaisyou = "0" Then
		'相場品一覧
		xSql = xSql & "                WHERE WK.相場品区分 = 2"
	Else
		'食材指定
		xSql = xSql & "                WHERE WK.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	xSql = xSql & "                  AND WK.企業CD NOT IN"
	xSql = xSql & "                        (SELECT 企業CD"
	xSql = xSql & "                           FROM VJ_買掛締 WITH(NOLOCK)"
	xSql = xSql & "                          WHERE 企業CD = WK.企業CD"
	xSql = xSql & "                            AND 仕入先CD = WK.仕入先CD"
	xSql = xSql & "                          GROUP BY 企業CD,仕入先CD"
	xSql = xSql & "                         HAVING MAX(買掛締年月日) > '" & agstrDate & "'"
	xSql = xSql & "                        )"
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "                  AND WK.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                  AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	'                              W_売価のGROUP BY対象
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "                      WK.作成日時"
    xSql = xSql & "                    , WK.SESSIONID"
    xSql = xSql & "                    , WK.企業CD"
	xSql = xSql & "                    , WK.仕入先CD"
	xSql = xSql & "                    , WK.出荷日"
	xSql = xSql & "                    , WK.企業食材CD"
	xSql = xSql & "                    , WK.業者食材CD"
	xSql = xSql & "                    , WK.業者食材名称"
	xSql = xSql & "                    , WK.規格"
	xSql = xSql & "                    , WK.相場品区分"
	xSql = xSql & "                    , WK.本部旧売価"
	xSql = xSql & "                    , WK.本部新売価"
	xSql = xSql & "                    , WK.前回本部旧売価"
	xSql = xSql & "                    , WK.前回本部新売価"
	xSql = xSql & "                    , WK.業者本部旧売価"
	xSql = xSql & "                    , WK.業者本部新売価"
	xSql = xSql & "                    , WK.業者前回本部旧売価"
	xSql = xSql & "                    , WK.業者前回本部新売価"
	xSql = xSql & "                    , WK.仕入先営業所CD"
	xSql = xSql & "                    , WK.ﾏｽﾀ単価"
	xSql = xSql & "              ) AS W_売価"
	'                            W_大集計[1]のFROM対象（W_大集計⇒W_前回単価）
	xSql = xSql & "         LEFT JOIN"
	'                            SELECT対象３（W_前回単価）
	xSql = xSql & "              (SELECT AA.企業CD"
	xSql = xSql & "                    , AA.仕入先CD"
	xSql = xSql & "                    , AA.企業食材CD"
	xSql = xSql & "                    , AA.業者食材CD"
	xSql = xSql & "                    , AA.仕入先営業所CD"
	xSql = xSql & "                    , AA.売上単価 AS 前回単価"
	'                                    W_前回単価のFROM対象（W_前回単価⇒AA、BB）
	xSql = xSql & "                FROM (SELECT TOP(1)"
	xSql = xSql & "                             HF.企業CD"
	xSql = xSql & "                           , HF.仕入先CD"
	xSql = xSql & "                           , HF.出荷日 AS 納品日"
	xSql = xSql & "                           , MF.企業食材CD"
	xSql = xSql & "                           , MF.業者食材CD"
	xSql = xSql & "                           , HF.仕入先営業所CD"
	xSql = xSql & "                           , MF.売上単価"
	xSql = xSql & "                        FROM (SELECT *"
	xSql = xSql & "                                FROM S_売上伝票HF WITH(NOLOCK)"
	xSql = xSql & "                               WHERE 企業CD = " & aglngSelectKigyo
	xSql = xSql & "                                 AND 仕入先CD = " & agintKigyoCd
	xSql = xSql & "                                 AND 出荷日 < '" & agstrDate & "'"
	xSql = xSql & "                             ) AS HF"
	xSql = xSql & "                       INNER JOIN"
	xSql = xSql & "                             S_売上伝票MF AS MF WITH(NOLOCK)"
	xSql = xSql & "                          ON HF.企業CD = MF.企業CD"
	xSql = xSql & "                         AND HF.企業伝票番号 = MF.企業伝票番号"
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                        LEFT JOIN"
		xSql = xSql & "                             (SELECT 企業CD"
		xSql = xSql & "                                   , 企業伝票番号"
		xSql = xSql & "                                FROM S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "                               WHERE 企業CD = " & aglngSelectKigyo
		xSql = xSql & "                             ) AS S_仕入伝票HF"
		xSql = xSql & "                          ON S_仕入伝票HF.企業CD = HF.企業CD"
		xSql = xSql & "                         AND S_仕入伝票HF.企業伝票番号 = HF.企業伝票番号"
	End If
	xSql = xSql & "                       WHERE 出荷日 < '" & agstrDate & "'"
	xSql = xSql & "                         AND HF.仕入先CD = " & agintKigyoCd
	xSql = xSql & "                         AND HF.仕入先営業所CD = "& agintTenpoCd
	If aglngSelectKigyo <> "NOSELECT" Then
		xSql = xSql & "                         AND HF.企業CD=" & aglngSelectKigyo
	End If
	If agintTaisyou = "1" Then
		'食材指定
		xSql = xSql & "                         AND MF.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "                         AND HF.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                         AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	xSql = xSql & "                       ORDER BY"
	xSql = xSql & "                             納品日 DESC"
	xSql = xSql & "                           , 売上単価"
	xSql = xSql & "                     ) AS AA"
	xSql = xSql & "               INNER JOIN"
	xSql = xSql & "                     (SELECT WK.企業CD"
	xSql = xSql & "                           , WK.仕入先CD"
	xSql = xSql & "                           , WK.仕入先営業所CD"
	xSql = xSql & "                           , WK.出荷日"
	xSql = xSql & "                           , WK.企業食材CD"
	xSql = xSql & "                           , WK.業者食材CD"
	xSql = xSql & "                           , 売上単価"
	xSql = xSql & "                        FROM (" & xWorkSubQuery & ") AS WK "
	If agintTaisyou = "1" Then
		'食材指定
		xSql = xSql & "                       WHERE WK.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	xSql = xSql & "                     ) AS BB"
	xSql = xSql & "                  ON AA.企業CD=BB.企業CD"
	xSql = xSql & "                 AND AA.仕入先CD=BB.仕入先CD"
	xSql = xSql & "                 AND AA.仕入先営業所CD=BB.仕入先営業所CD"
	xSql = xSql & "                 AND AA.企業食材CD=BB.企業食材CD"
	xSql = xSql & "                 AND AA.業者食材CD=BB.業者食材CD"
	xSql = xSql & "              ) AS W_前回単価"
	xSql = xSql & "           ON W_売価.企業CD = W_前回単価.企業CD"
	xSql = xSql & "          AND W_売価.仕入先CD = W_前回単価.仕入先CD"
	xSql = xSql & "          AND W_売価.仕入先営業所CD = W_前回単価.仕入先営業所CD"
	xSql = xSql & "          AND W_売価.企業食材CD = W_前回単価.企業食材CD"
	xSql = xSql & "          AND W_売価.業者食材CD = W_前回単価.業者食材CD"
	'                            W_大集計[1]のFROM対象（W_大集計⇒W_今回単価）
	xSql = xSql & "         LEFT JOIN"
	'                            SELECT対象４（W_今回単価）
	xSql = xSql & "              (SELECT AA.企業CD"
	xSql = xSql & "                    , AA.仕入先CD"
	xSql = xSql & "                    , AA.企業食材CD"
	xSql = xSql & "                    , AA.業者食材CD"
	xSql = xSql & "                    , AA.仕入先営業所CD"
	xSql = xSql & "                    , MAX(BB.売上単価) AS 今回単価"
	'                                    W_今回単価のFROM対象（W_今回単価⇒AA、BB）
	xSql = xSql & "                 FROM (SELECT WK.企業CD"
	xSql = xSql & "                            , WK.仕入先CD"
	xSql = xSql & "                            , MAX(WK.出荷日) AS 納品日"
	xSql = xSql & "                            , WK.企業食材CD"
	xSql = xSql & "                            , WK.業者食材CD"
	xSql = xSql & "                            , WK.仕入先営業所CD"
	xSql = xSql & "                        FROM (" & xWorkSubQuery & ") AS WK "
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                         LEFT JOIN"
		xSql = xSql & "                              (SELECT 企業CD"
		xSql = xSql & "                                    , 企業伝票番号"
		xSql = xSql & "                                 FROM S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "                                WHERE 企業CD = " & aglngSelectKigyo
		xSql = xSql & "                              ) AS S_仕入伝票HF"
		xSql = xSql & "                           ON S_仕入伝票HF.企業CD=WK.企業CD"
		xSql = xSql & "                          AND S_仕入伝票HF.企業伝票番号=WK.企業伝票番号"
	End If
	xSql = xSql & "                        WHERE 1 = 1" '「AND～～」で繋げていくためのダミー条件
	If agintTaisyou = "1" Then
		'食材指定
		xSql = xSql & "                          AND WK.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "                          AND WK.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                          AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	xSql = xSql & "                        GROUP BY"
	xSql = xSql & "                              WK.企業CD"
	xSql = xSql & "                            , WK.仕入先CD"
	xSql = xSql & "                            , WK.企業食材CD"
	xSql = xSql & "                            , WK.業者食材CD"
	xSql = xSql & "                            , WK.仕入先営業所CD"
	xSql = xSql & "                      ) AS AA"
	xSql = xSql & "                INNER JOIN"
	xSql = xSql & "                      (SELECT WK.企業CD"
	xSql = xSql & "                            , WK.仕入先CD"
	xSql = xSql & "                            , WK.仕入先営業所CD,出荷日"
	xSql = xSql & "                            , WK.企業食材CD"
	xSql = xSql & "                            , WK.業者食材CD"
	xSql = xSql & "                            , 売上単価"
	xSql = xSql & "                        FROM (" & xWorkSubQuery & ") AS WK "
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                         LEFT JOIN"
		xSql = xSql & "                              (SELECT 企業CD"
		xSql = xSql & "                                    , 企業伝票番号"
		xSql = xSql & "                                 FROM S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "                                WHERE 企業CD = " & aglngSelectKigyo
		xSql = xSql & "                              ) AS S_仕入伝票HF"
		xSql = xSql & "                           ON S_仕入伝票HF.企業CD = WK.企業CD"
		xSql = xSql & "                          AND S_仕入伝票HF.企業伝票番号 = WK.企業伝票番号"
	End If
	xSql = xSql & "                        WHERE 1 = 1"
	If agintTaisyou = "1" Then
		'食材指定
		xSql = xSql & "                          AND WK.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "                          AND WK.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                          AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	xSql = xSql & "                      ) AS BB"
	xSql = xSql & "                   ON AA.企業CD=BB.企業CD"
	xSql = xSql & "                  AND AA.仕入先CD=BB.仕入先CD"
	xSql = xSql & "                  AND AA.仕入先営業所CD=BB.仕入先営業所CD"
	xSql = xSql & "                  AND AA.企業食材CD=BB.企業食材CD"
	xSql = xSql & "                  AND AA.業者食材CD=BB.業者食材CD"
	xSql = xSql & "                  AND AA.納品日=BB.出荷日"
	'                                    W_今回単価のGROUP BY対象
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "                      AA.企業CD"
	xSql = xSql & "                    , AA.仕入先CD"
	xSql = xSql & "                    , AA.企業食材CD"
	xSql = xSql & "                    , AA.業者食材CD"
	xSql = xSql & "                    , AA.仕入先営業所CD"
	xSql = xSql & "              ) AS W_今回単価"
	xSql = xSql & "           ON W_売価.企業CD = W_今回単価.企業CD"
	xSql = xSql & "          AND W_売価.仕入先CD = W_今回単価.仕入先CD"
	xSql = xSql & "          AND W_売価.仕入先営業所CD = W_今回単価.仕入先営業所CD"
	xSql = xSql & "          AND W_売価.企業食材CD = W_今回単価.企業食材CD"
	xSql = xSql & "          AND W_売価.業者食材CD = W_今回単価.業者食材CD"
	'                            W_大集計[1]のFROM対象（W_大集計⇒AA）
	xSql = xSql & "        LEFT JOIN"
	xSql = xSql & "             ("
	'                                 SELECT対象５（AA）
	xSql = xSql & "              SELECT WK.企業CD"
	xSql = xSql & "                   , WK.仕入先CD"
	xSql = xSql & "                   , WK.企業食材CD"
	xSql = xSql & "                   , WK.業者食材CD"
	xSql = xSql & "                   , WK.仕入先営業所CD"
	xSql = xSql & "                   , COUNT(WK.企業CD) AS 行数"
	xSql = xSql & "                FROM (" & xWorkSubQuery & ") AS WK "
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                LEFT JOIN"
		xSql = xSql & "                     (SELECT 企業CD"
		xSql = xSql & "                           , 企業伝票番号"
		xSql = xSql & "                        FROM S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "                       WHERE 企業CD = " & aglngSelectKigyo
		xSql = xSql & "                     ) AS S_仕入伝票HF"
		xSql = xSql & "                  ON S_仕入伝票HF.企業CD=WK.企業CD"
		xSql = xSql & "                 AND S_仕入伝票HF.企業伝票番号=WK.企業伝票番号"
	End If
	xSql = xSql & "               WHERE 1 = 1"  '「AND～～」で繋げていくためのダミー条件
	If agintTaisyou = "1" Then
		'食材指定
		xSql = xSql & "                 AND WK.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "                 AND WK.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & "                 AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	xSql = xSql & "               GROUP BY"
	xSql = xSql & "                     WK.企業CD"
	xSql = xSql & "                   , WK.仕入先CD"
	xSql = xSql & "                   , WK.企業食材CD"
	xSql = xSql & "                   , WK.業者食材CD"
	xSql = xSql & "                   , WK.仕入先営業所CD"
	xSql = xSql & "             ) AS AA"
	xSql = xSql & "          ON W_売価.企業CD=AA.企業CD"
	xSql = xSql & "         AND W_売価.仕入先CD=AA.仕入先CD"
	xSql = xSql & "         AND W_売価.仕入先営業所CD=AA.仕入先営業所CD"
	xSql = xSql & "         AND W_売価.企業食材CD=AA.企業食材CD"
	xSql = xSql & "         AND W_売価.業者食材CD=AA.業者食材CD" & vbCRLF
	'                                W_大集計[1]のGROUP BY対象
	xSql = xSql & "       GROUP BY"
	xSql = xSql & "             作成日時"
	xSql = xSql & "           , SESSIONID"
	xSql = xSql & "           , W_売価.企業CD"
	xSql = xSql & "           , W_売価.仕入先CD"
	xSql = xSql & "           , W_売価.企業食材CD"
	xSql = xSql & "           , W_売価.業者食材CD"
	xSql = xSql & "           , 業者食材名称"
	xSql = xSql & "           , 規格"
	xSql = xSql & "           , 相場品区分"
	xSql = xSql & "           , 前回単価"
	xSql = xSql & "           , 今回単価"
	xSql = xSql & "           , 行数"
	xSql = xSql & "           , 本部旧売価"
	xSql = xSql & "           , 本部新売価"
	xSql = xSql & "           , 前回本部旧売価"
	xSql = xSql & "           , 前回本部新売価"
	xSql = xSql & "           , 業者本部旧売価"
	xSql = xSql & "           , 業者本部新売価"
	xSql = xSql & "           , 業者前回本部旧売価"
	xSql = xSql & "           , 業者前回本部新売価"
	xSql = xSql & "           , W_売価.仕入先営業所CD"
	xSql = xSql & "           , ﾏｽﾀ単価"
	xSql = xSql & "       UNION ALL "
	'                           SELECT対象６（W_大集計[2]：企業起票の業者未確認伝票）
	xSql = xSql & "      SELECT '"& agstrCreateDateTime &"' AS 作成日時"
	xSql = xSql & "           , '"& Session.SessionID &"' AS SESSIONID"
	xSql = xSql & "           , HF.企業CD,HF.仕入先CD,仕入日 AS 納品日"
	xSql = xSql & "           , MF.企業食材CD,MF.業者食材CD"
	xSql = xSql & "           , VM.業者食材名称"
	xSql = xSql & "           , VM.規格"
	xSql = xSql & "           , VM.相場品区分"
	xSql = xSql & "           , NULL AS 前回単価"
	xSql = xSql & "           , MAX(仕入単価) AS 今回単価"
	xSql = xSql & "           , COUNT(MF.企業食材CD) AS 行数"
	xSql = xSql & "           , VM.本部旧売価"
	xSql = xSql & "           , VM.本部新売価"
	xSql = xSql & "           , VM.前回本部旧売価"
	xSql = xSql & "           , VM.前回本部新売価"
	xSql = xSql & "           , VM.業者本部旧売価"
	xSql = xSql & "           , VM.業者本部新売価"
	xSql = xSql & "           , VM.業者前回本部旧売価"
	xSql = xSql & "           , VM.業者前回本部新売価"
	xSql = xSql & "           , HF.仕入先営業所CD"
	xSql = xSql & "           , CASE WHEN VM.新単価開始日 > '" & agstrDate & "'"
	xSql = xSql & "                  THEN VM.本部旧売価"
	xSql = xSql & "                  ELSE VM.本部新売価"
	xSql = xSql & "              END AS ﾏｽﾀ単価"
	'                           W_大集計[2]のFROM対象（W_大集計⇒S_入出荷予定伝票HF、S_入出荷予定伝票MF、VM）
	xSql = xSql & "        FROM (SELECT *"
	xSql = xSql & "                FROM S_入出荷予定伝票HF WITH(NOLOCK)"
	xSql = xSql & "               WHERE 企業CD=" & aglngSelectKigyo
	xSql = xSql & "                 AND 仕入先CD=" & agintKigyoCd
	xSql = xSql & "                 AND 仕入日='" & agstrDate & "'"
	xSql = xSql & "             ) AS HF"
	xSql = xSql & "       INNER JOIN"
	xSql = xSql & "             S_入出荷予定伝票MF AS MF WITH(NOLOCK)"
	xSql = xSql & "          ON HF.企業CD=MF.企業CD"
	xSql = xSql & "         AND HF.企業伝票番号=MF.企業伝票番号"
	xSql = xSql & "            LEFT LOOP JOIN"
	xSql = xSql & "                 (SELECT *"
	xSql = xSql & "                    FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
	xSql = xSql & "                   WHERE 企業CD = " & aglngSelectKigyo
	xSql = xSql & "                     AND 開始日 <= '" & agstrDate & "'"
	xSql = xSql & "                     AND 終了日 > '" & agstrDate & "'"
	xSql = xSql & "                 ) AS VM"
	xSql = xSql & "              ON HF.企業CD = VM.企業CD"
	xSql = xSql & "             AND HF.店舗CD = VM.店舗CD"
	xSql = xSql & "             AND MF.企業食材CD = VM.企業食材CD"
	xSql = xSql & "             AND HF.仕入先CD = VM.仕入先CD"
	'                           W_大集計[2]のWHERE条件
	xSql = xSql & "       WHERE 仕入日='"& agstrDate &"'"
	xSql = xSql & "         AND HF.仕入先CD="& agintKigyoCd
	xSql = xSql & "         AND HF.仕入先営業所CD="& agintTenpoCd
	If agintTaisyou = "0" Then
		'相場品一覧
		xSql = xSql & "         AND VM.相場品区分 = 2"
	Else
		'食材指定
		xSql = xSql & "         AND MF.業者食材CD='" & aglngShokuzaiCd & "'"
	End If
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & "         AND HF.発注日=''"
	End If
	If aglngSelectKigyo <> "NOSELECT" Then
		xSql = xSql & "         AND HF.企業CD=" & aglngSelectKigyo
	End If
	xSql = xSql & "         AND HF.企業CD NOT IN "
	xSql = xSql & "                       (SELECT 企業CD"
	xSql = xSql & "                          FROM VJ_買掛締 WITH(NOLOCK)"
	xSql = xSql & "                         WHERE 企業CD=HF.企業CD"
	xSql = xSql & "                           AND 仕入先CD=HF.仕入先CD"
	xSql = xSql & "                         GROUP BY"
	xSql = xSql & "                               企業CD,仕入先CD"
	xSql = xSql & "                        HAVING MAX(買掛締年月日)>'"& agstrDate &"'"
	xSql = xSql & "                       )"
	xSql = xSql & "         AND HF.出荷確定ﾌﾗｸﾞ=0"
	xSql = xSql & "       GROUP BY"
	xSql = xSql & "             HF.企業CD"
	xSql = xSql & "           , HF.仕入先CD"
	xSql = xSql & "           , 仕入日"
	xSql = xSql & "           , MF.企業食材CD"
	xSql = xSql & "           , MF.業者食材CD"
	xSql = xSql & "           , VM.業者食材名称"
	xSql = xSql & "           , VM.規格"
	xSql = xSql & "           , VM.相場品区分"
	xSql = xSql & "           , VM.本部旧売価"
	xSql = xSql & "           , VM.本部新売価"
	xSql = xSql & "           , VM.前回本部旧売価"
	xSql = xSql & "           , VM.前回本部新売価"
	xSql = xSql & "           , VM.業者本部旧売価"
	xSql = xSql & "           , VM.業者本部新売価"
	xSql = xSql & "           , VM.業者前回本部旧売価"
	xSql = xSql & "           , VM.業者前回本部新売価"
	xSql = xSql & "           , HF.仕入先営業所CD"
	xSql = xSql & "           , CASE WHEN VM.新単価開始日 > '" & agstrDate & "'"
	xSql = xSql & "                  THEN VM.本部旧売価"
	xSql = xSql & "                  ELSE VM.本部新売価"
	xSql = xSql & "              END "
	xSql = xSql & "       ) AS W_大集計" & vbCRLF
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       作成日時"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , W_大集計.企業CD"
	xSql = xSql & "     , W_大集計.仕入先CD"
	xSql = xSql & "     , W_大集計.企業食材CD"
	xSql = xSql & "     , W_大集計.業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 相場品区分"
	xSql = xSql & "     , 本部旧売価"
	xSql = xSql & "     , 本部新売価"
	xSql = xSql & "     , 前回本部旧売価"
	xSql = xSql & "     , 前回本部新売価"
	xSql = xSql & "     , 業者本部旧売価"
	xSql = xSql & "     , 業者本部新売価"
	xSql = xSql & "     , 業者前回本部旧売価"
	xSql = xSql & "     , 業者前回本部新売価"
	xSql = xSql & "     , W_大集計.仕入先営業所CD"
	xSql = xSql & "     , ﾏｽﾀ単価 "
	xSql = xSql & "HAVING MAX(納品日) = '"& agstrDate & "'"
	xSql = xSql & " ORDER BY W_大集計.企業食材CD"
	
	' ◆暫定対応 タイムアウトの発生するタバタ食品様のみ、タイムアウト秒数延長
	If agintKigyoCd = "20103996" Then
		xTimeoutExtensionFlg = True
	Else
		xTimeoutExtensionFlg = False	
	End If
	asTimeCheckPoint("SQL文後")
	If Not(cfExecSqlSpecial(xSql, xTimeoutExtensionFlg, SQL_TIMEOUT_SPECIAL)) Then
		Call csOutputLogTxt(err.number, "afCreateWkData(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(1002)
		Exit Function
	End If
	asTimeCheckPoint("SQL実行後")
	
	afCreateWkData = True
	
End Function

Function afUpdateWkData
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_出荷単価一括更新のデータ更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2004/01/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql			'SQL文
	Dim xIdx			'一時INDEX
	
	afUpdateWkData = False
	
On Error Resume Next

	'入力値＝マスタ単価の場合、「更新」押下でも「マスタ単価反映」押下とみなす
	If CStr(agintKousin) = "0" and CStr(agintTaisyou) = "1" Then '「更新」押下で、対象：商品指定
		If CStr(Trim(Request("txtHenTanka0"))) <> "" then
			If CCur(Trim(Request("hidMstTanka0"))) = CCur(Trim(Request("txtHenTanka0"))) Then 'マスタ単価＝入力値
				agintKousin = 1
			End If
		End If
	End If
	
	For xIdx=0 To CInt(Request("selKensu"))-1
		'「更新」クリック時
		if agintKousin = 0 then
			If Request("hidWKKigyoCd" & xIdx) <> "" Then
				xSql = ""
				xSql = xSql & "UPDATE WJ_出荷単価一括更新"
				'「更新」クリック時は入力値をWKの単価に入れる
				If Trim(Request("txtHenTanka" & xIdx)) <> "" Then
					xSql = xSql & "   SET 単価=" & Request("txtHenTanka" & xIdx)
				Else
					xSql = xSql & "   SET 単価=NULL"
				End If
				xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
				xSql = xSql & "    AND 作成日時='"& agstrCreateDateTime &"'"
				xSql = xSql & "    AND 企業CD=" & Request("hidWKKigyoCd" & xIdx)
				xSql = xSql & "    AND 仕入先CD=" & Request("hidWKShiireCd" & xIdx)
				xSql = xSql & "    AND 企業食材CD='" & Request("hidKSyokuCD" & xIdx) & "'"
				xSql = xSql & "    AND 業者食材CD='" & Request("hidGSyokuCD" & xIdx) & "'"
				'SQL実行
				objConn.execute(xSql)
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afUpdateWkData(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Call asDisplayMsg(1003)
					Exit Function
				End If
			End If
		else
			If Request("hidMstTanka" & xIdx) <> "" Then
				xSql = ""
				xSql = xSql & "UPDATE WJ_出荷単価一括更新"
				'「ﾏｽﾀ単価反映」クリック時は表示してあるﾏｽﾀ単価をWKの単価へ。
				xSql = xSql & "   SET 単価=" & Request("hidMstTanka" & xIdx)
				xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
				xSql = xSql & "    AND 作成日時='"& agstrCreateDateTime &"'"
				xSql = xSql & "    AND 企業CD=" & Request("hidWKKigyoCd" & xIdx)
				xSql = xSql & "    AND 仕入先CD=" & Request("hidWKShiireCd" & xIdx)
				xSql = xSql & "    AND 企業食材CD='" & Request("hidKSyokuCD" & xIdx) & "'"
				xSql = xSql & "    AND 業者食材CD='" & Request("hidGSyokuCD" & xIdx) & "'"
				'SQL実行
				objConn.execute(xSql)
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afUpdateWkData(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Call asDisplayMsg(1003)
					Exit Function
				End If
			End If
		End If
	Next
	
	afUpdateWkData = True
	
End Function


Function afUpdateWkDataNull
'************************************************************************
'*  関数名      : Function afUpdateWkDataNull()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_出荷単価一括更新の一括(重複区分ONデータ空白)更新
'*              : 単価変更がない項目用処理？
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2004/01/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql			'SQL文
	
	afUpdateWkDataNull = False
	
On Error Resume Next
	
	xSql = "UPDATE WJ_出荷単価一括更新"
	xSql = xSql & " SET 単価=NULL"
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='"& agstrCreateDateTime &"'"
	xSql = xSql & " AND 今回単価重複区分=0"
	xSql = xSql & " AND 今回単価 = 単価"
	'SQL実行
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWkDataNull(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(1004)
		Exit Function
	End If
	
	afUpdateWkDataNull = True
	
End Function


Function afGetStatus
'************************************************************************
'*  関数名      : Function afGetStatus()
'*  版数        : 001
'*  機能概要    : ステータステーブルのデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2004/01/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql			'SQL文
	Dim xResult
	
	afGetStatus = False
	
	'ステータステーブルデータの取得：更新バッチの状況確認
	xSql = "SELECT ｽﾃｰﾀｽ FROM WJ_出荷単価一括更新監視"
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDateTime & "'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xResult, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetStatus(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asDisplayMsg(1005)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し処理⇒これもエラー
			Call asDisplayMsg(1006)
			Exit Function
	End Select
	
	agintSyoriResult = xResult
	
	afGetStatus = True
	
End Function


Function afExecTankaIkkatsuHenkou
'************************************************************************
'*  関数名      : Function afExecTankaIkkatsuHenkou()
'*  版数        : 001
'*  機能概要    : ステータステーブルにレコード追加⇒出荷単価一括変更EXE実行
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*  　　　　    : 2011/04/28 Rev 11.4.20 ｺﾏﾝﾄﾞﾗｲﾝの引数項目の追加【更新区分、仕入先CD】 BY 江﨑
'************************************************************************
Dim xSql			'SQL文
Dim wshShell		'オブジェクト

	
	afExecTankaIkkatsuHenkou = False
	
On Error Resume Next
	
	'ステータステーブルにレコード追加
	xSql = "INSERT INTO WJ_出荷単価一括更新監視 (SESSIONID,作成日時,ｽﾃｰﾀｽ)"
	xSql = xSql & " VALUES ("
	xSql = xSql & "'" & Session.SessionID & "'"
	xSql = xSql & ",'" & agstrCreateDateTime & "'"
	xSql = xSql & "," & STATE_UPDATE_WAIT
	xSql = xSql & ")"
	'SQL実行
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecTankaIkkatsuHenkou(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(1007)
		Exit Function
	End If
		
	'出荷単価一括変更EXE実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gjp130.exe " & ASPIT_TYPE & agstrCreateDateTime & left(Session.SessionID & "                   ",20) & agintKousin & agintKigyoCd
	Set wshShell=Nothing
	
	afExecTankaIkkatsuHenkou = True
	
End Function


Function afGetZenkaiTanka(apintIndx,ByRef apstrColor,ByRef apstrValue)
'************************************************************************
'*  関数名      : Function afGetZenkaiTanka()
'*  版数        : 001
'*  機能概要    : 前回単価の取得
'*  引数        : apintIndx     : INDEX
'*              : apstrColor    : 文字色(OUT)
'*              : apstrValue    : 前回単価の金額文字列
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResult
	
	afGetZenkaiTanka = False
	
	'前回単価の件数取得：単価が異なる伝票が複数あるか画面に表示する為
	xSql = "SELECT COUNT(*) AS 前回単価件数"
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT 売上単価 AS 単価 FROM "
	xSql = xSql & "(SELECT * FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & " AND 仕入先CD=" & agintKigyoCd & " AND 出荷日='" & agstrDate & "'"
	xSql = xSql & ") AS 主HF"
	xSql = xSql & " INNER JOIN S_売上伝票MF AS 主MF"
	xSql = xSql & " ON 主HF.企業CD=主MF.企業CD AND 主HF.企業伝票番号=主MF.企業伝票番号"
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
		xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & ") AS S_仕入伝票HF"
		xSql = xSql & " ON S_仕入伝票HF.企業CD=主HF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=主HF.企業伝票番号"
	End If
	xSql = xSql & " WHERE 主HF.企業CD=" & agWorkData(8,apintIndx)			'企業CD
	xSql = xSql & " AND 主HF.仕入先CD=" & agWorkData(9,apintIndx)			'仕入先CD
	xSql = xSql & " AND 主HF.仕入先営業所CD=" & agWorkData(20,apintIndx)	'営業所CD
	xSql = xSql & " AND 主MF.企業食材CD='" & agWorkData(10,apintIndx) &"'"	'企業食材CD
	xSql = xSql & " AND 主MF.業者食材CD='" & agWorkData(0,apintIndx) &"'"	'業者食材CD
	xSql = xSql & " AND 主HF.出荷日=(SELECT MAX(出荷日) FROM "				'納品日
	xSql = xSql & "(SELECT * FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & " AND 仕入先CD=" & agintKigyoCd & " AND 出荷日='" & agstrDate & "'"
	xSql = xSql & ") AS 副HF"
	xSql = xSql & " INNER JOIN S_売上伝票MF AS 副MF"
	xSql = xSql & " ON 副HF.企業CD=副MF.企業CD AND 副HF.企業伝票番号=副MF.企業伝票番号"
	xSql = xSql & " WHERE 副HF.企業CD="& agWorkData(8,apintIndx)			'企業CD
	xSql = xSql & " AND 副HF.仕入先CD="& agWorkData(9,apintIndx)			'仕入先CD
	xSql = xSql & " AND 副HF.仕入先営業所CD="& agWorkData(20,apintIndx)		'営業所CD
	xSql = xSql & " AND 副MF.企業食材CD='"& agWorkData(10,apintIndx) & "'"	'企業食材CD
	xSql = xSql & " AND 副MF.業者食材CD='"& agWorkData(0,apintIndx) & "'"	'業者食材CD
	xSql = xSql & " AND 副HF.出荷日 < '"& agWorkData(19,apintIndx) & "'"	'納品日
	xSql = xSql & ")"
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & " AND 主HF.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	xSql = xSql & ") AS 前回単価データ"
	xSql = xSql & " "
	xSql = xSql & "WHERE 単価<>" & agWorkData(4,apintIndx)				'前回単価
	'SQL実行
	Select Case cfGetSearchData(xSql,xResult,False)
	Case SQL_NG
	'エラー時の処理
	'	Response.Write vbCRLF & "<!--" & xSql & "-->"
	'	Call asDisplayMsg(1008)
	'	Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
	'	Call asDisplayMsg(2008)
	'	Exit Function
	Case SQL_SUCCESS
	End Select
	
	'NULL・空白対応
	if trim(agWorkData(4,apintIndx)) <> "" then
		'前回単価件数が1以上の場合、重複区分をONにし、文字色を赤にする
		if xResult > 0 then 
			xSql = "UPDATE WJ_出荷単価一括更新 "
			xSql = xSql & "SET 前回単価重複区分 = 1 "
			xSql = xSql & "WHERE SESSIONID = '" & agWorkData(21,apintIndx) & "' "
			xSql = xSql	& "AND 作成日時='"& agWorkData(22,apintIndx) &"' "
			xSql = xSql & "AND 企業CD = " & agWorkData(8,apintIndx) & " "
			xSql = xSql & "AND 仕入先CD = " & agWorkData(9,apintIndx) & " "
			xSql = xSql & "AND 企業食材CD = '" & agWorkData(10,apintIndx) & "' "
			xSql = xSql & "AND 業者食材CD = '" & agWorkData(0,apintIndx) & "' "
			
			objConn.execute(xSql)
			'エラーチェック
			if err <> 0 then
				'	Response.Write vbCRLF & "<!--" & xSql & "-->"
				'	Call asDisplayMsg(1009)
				'	Exit Function
			end if
			apstrColor = "red"
		else
			apstrColor = "black"
		end if
		apstrValue = FormatNumber(cdbl(agWorkData(4,apintIndx)),2,-1,0,-1)
	else
		apstrColor = "black"
		apstrValue = agWorkData(4,apintIndx) & "&nbsp;"
	end if
	
	afGetZenkaiTanka = True
	
End Function


Function afGetKonkaiTanka(apintIndx,ByRef apstrColor,ByRef apstrValue)
'************************************************************************
'*  関数名      : Function afGetKonkaiTanka()
'*  版数        : 001
'*  機能概要    : 今回単価の取得
'*  引数        : apintIndx     : INDEX
'*              : apstrColor    : 文字色(OUT)
'*              : apstrValue    : 今回単価の金額文字列
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2   伝票制御機能追加 by T.Yoshimura
'*				: 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'************************************************************************
Dim xSql			'SQL文
Dim xResult
	
	afGetKonkaiTanka = False
	
	'今回単価の件数取得：単価が異なる伝票が複数あるか画面に表示する為
	xSql = "SELECT COUNT(*) AS 今回単価件数"
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT 売上単価 AS 単価 FROM "
	xSql = xSql & "(SELECT * FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & " AND 仕入先CD=" & agintKigyoCd & " AND 出荷日='" & agstrDate & "'"
	xSql = xSql & ") AS 売伝HF"
	xSql = xSql & " INNER JOIN S_売上伝票MF AS 売伝MF"
	xSql = xSql & " ON 売伝HF.企業CD=売伝MF.企業CD AND 売伝HF.企業伝票番号=売伝MF.企業伝票番号"
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
		xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & ") AS S_仕入伝票HF"
		xSql = xSql & " ON S_仕入伝票HF.企業CD=売伝HF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=売伝HF.企業伝票番号"
	End If
	xSql = xSql & " WHERE 売伝HF.企業CD=" & agWorkData(8,apintIndx)				'企業CD
	xSql = xSql & " AND 売伝HF.仕入先CD=" & agWorkData(9,apintIndx)				'仕入先CD
	xSql = xSql & " AND 売伝HF.仕入先営業所CD=" & agWorkData(20,apintIndx)		'営業所CD
	xSql = xSql & " AND 売伝MF.企業食材CD='" & agWorkData(10,apintIndx) & "'"	'企業食材CD
	xSql = xSql & " AND 売伝MF.業者食材CD='" & agWorkData(0,apintIndx) & "'"	'業者食材CD
	xSql = xSql & " AND 売伝HF.出荷日='"& agWorkData(19,apintIndx) & "'"		'納品日
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & " AND 売伝HF.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号 IS NULL"
	End If
	'xSql = xSql & " AND 売伝HF.企業CD NOT IN (SELECT 企業CD FROM S_買掛締F"
	xSql = xSql & " AND 売伝HF.企業CD NOT IN (SELECT 企業CD FROM VJ_買掛締"
	xSql = xSql & " WHERE 企業CD=売伝HF.企業CD AND 仕入先CD=売伝HF.仕入先CD"
	xSql = xSql & " GROUP BY 企業CD,仕入先CD"
	xSql = xSql & " HAVING MAX(買掛締年月日)>'" & agWorkData(19,apintIndx) &"'"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT 仕入単価 AS 単価 FROM S_入出荷予定伝票HF AS 予伝HF"
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF AS 予伝MF"
	xSql = xSql & " ON 予伝HF.企業CD=予伝MF.企業CD AND 予伝HF.企業伝票番号=予伝MF.企業伝票番号"
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF"
		xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & ") AS S_売上伝票HF"
		xSql = xSql & " ON S_売上伝票HF.企業CD=予伝HF.企業CD"
		xSql = xSql & " AND S_売上伝票HF.企業伝票番号=予伝HF.企業伝票番号"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
		xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & ") AS S_仕入伝票HF"
		xSql = xSql & " ON S_仕入伝票HF.企業CD=予伝HF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=予伝HF.企業伝票番号"
	End If
	xSql = xSql & " WHERE 予伝HF.企業CD=" & agWorkData(8,apintIndx)					'企業CD
	xSql = xSql & " AND 予伝HF.仕入先CD=" & agWorkData(9,apintIndx)					'仕入先CD
	xSql = xSql & " AND 予伝HF.仕入先営業所CD=" & agWorkData(20,apintIndx)			'営業所CD
	xSql = xSql & " AND 予伝MF.企業食材CD='" & agWorkData(10,apintIndx) & "'"		'企業食材CD
	xSql = xSql & " AND 予伝MF.業者食材CD='" & agWorkData(0,apintIndx) & "'"		'業者食材CD
	xSql = xSql & " AND 予伝HF.仕入日='" & agWorkData(19,apintIndx) & "'"			'納品日
	If agintDenpyoSeigyoKubun = 1 or agintDenpyoSeigyoKubun = 2 Then
		'発注分を伝票制御
		xSql = xSql & " AND 予伝HF.発注日=''"
	End If
	If agintDenpyoSeigyoKubun = 2 or agintDenpyoSeigyoKubun = 3 Then
		'双方伝票確定済みを伝票制御
		xSql = xSql & " AND (S_売上伝票HF.企業伝票番号 IS NULL OR S_仕入伝票HF.企業伝票番号 IS NULL)"
	End If
	'xSql = xSql & " AND 予伝HF.企業CD NOT IN (SELECT 企業CD FROM S_買掛締F "
	xSql = xSql & " AND 予伝HF.企業CD NOT IN (SELECT 企業CD FROM VJ_買掛締 "
	xSql = xSql & " WHERE 企業CD=予伝HF.企業CD "
	xSql = xSql & " AND 仕入先CD=予伝HF.仕入先CD "
	xSql = xSql & " GROUP BY 企業CD,仕入先CD "
	xSql = xSql & " HAVING MAX(買掛締年月日)>'"& agWorkData(19,apintIndx) &"'"
	xSql = xSql & ")"
	xSql = xSql & ") AS 前回単価データ "
	xSql = xSql & "WHERE 単価 <> "& agWorkData(5,apintIndx) &" "			'今回単価
	
	'Response.Write vbCRLF & agEnableButtons & "今回単価の件数取得"
	'Response.Write "<textarea name=""xSql"" cols=""120"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,xResult,False)
	Case SQL_NG
	'エラー時の処理
	'	Response.Write vbCRLF & "<!--" & xSql & "-->"
	'	Call asDisplayMsg(1010)
	'	Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
	'	Call asDisplayMsg(2010)
	'	Exit Function
	Case SQL_SUCCESS
	End Select
	
	'NULL・空白対応
	if trim(agWorkData(5,apintIndx)) <> "" then
		'今回単価件数が1以上の場合、重複区分をONにし、文字色を赤にする
		if xResult > 0 then 
			xSql = "UPDATE WJ_出荷単価一括更新 "
			xSql = xSql & "SET 今回単価重複区分 = 1 "
			xSql = xSql & "WHERE SESSIONID = '" & agWorkData(21,apintIndx) & "' "
			xSql = xSql	& "AND 作成日時='"& agWorkData(22,apintIndx) &"' "
			xSql = xSql & "AND 企業CD = " & agWorkData(8,apintIndx) & " "
			xSql = xSql & "AND 仕入先CD = " & agWorkData(9,apintIndx) & " "
			xSql = xSql & "AND 企業食材CD = '" & agWorkData(10,apintIndx) & "' "
			xSql = xSql & "AND 業者食材CD = '" & agWorkData(0,apintIndx) & "' "
			
			objConn.execute(xSql)
			'エラーチェック
			if err <> 0 then
				'	Response.Write vbCRLF & "<!--" & xSql & "-->"
				'	Call asDisplayMsg(1011)
				'	Exit Function
			end if
			apstrColor = "red"
		else
			apstrColor = "black"
		end if
		apstrValue = FormatNumber(cdbl(agWorkData(5,apintIndx)),2,-1,0,-1)
	else
		apstrColor = "black"
		apstrValue = agstrTblData(5,apintIndx) & "&nbsp;"
	end if
	
	afGetKonkaiTanka = True
	
End Function


Sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML()
'*  版数        : 001
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*  　　　　    : 2011/04/28 Rev 11.4.20 商品指定の場合ﾏｽﾀ単価を表示 BY 江﨑
'************************************************************************
	Dim xPage					'現在ページ
	Dim xPageMax				'総ページ数
	Dim xVisibleBtnPrev			'前のデータ可視スタイル
	Dim xVisibleBtnNext			'前のデータ可視スタイル
	Dim xIdx					'一時INDEX
	Dim xstrSoubahinKbn			'一時値（相場品区分）
	Dim xstrZenTankaColor		'文字色（前回単価用）
	Dim xstrZenTankaValue		'一時値（前回単価用）
	Dim xstrKonTankaColor		'文字色（今回単価用）
	Dim xstrKonTankaValue		'一時値（今回単価用）
	Dim xstrMasuTankaColor		'文字色（ﾏｽﾀ単価用）
	Dim xstrMasuTankaValue		'一時値（ﾏｽﾀ単価用）
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agWorkCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	If agWorkResult=BUTTON_NEXT Or agWorkResult=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agWorkResult=BUTTON_BACK Or agWorkResult=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
%>
<script Language="JavaScript">
<!--
//前のデータ
function movePrev() {
	if (parent.fraCommand.KousinChk()==false) {
		return false;
	}
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=2;
	frmList.submit();
}
//次のデータ
function moveNext() {
	if (parent.fraCommand.KousinChk()==false) {
		return false;
	}
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=1;
	frmList.submit();
}
//指定ページへ
function movePage(targetPage) {
	if (parent.fraCommand.KousinChk()==false) {
		document.getElementById("idSselPage").selectedIndex = <%= xPage-1%>;
		return false;
	}
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=1;
	frmList.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmList.submit();
}
-->
</script>
<body onload="CommandRedrawOK();">
<table WIDTH="750px" HEIGHT="30px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td WIDTH="100px" HEIGHT="25px" ALIGN="right" VALIGN="center">
	</td>
	<td WIDTH="90px" HEIGHT="25px" ALIGN="right" VALIGN="center">
		<input type="button" value="前のデータ" name="btnPrev" onclick="movePrev();" style="HEIGHT: 23px; WIDTH: 80px; visibility:<% =xVisibleBtnPrev %>">
	</td>
	<td NOWRAP>
		<table WIDTH="240px" HEIGHT="25px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">
					件数：<strong><% =agWorkCount %></strong>件（
					<select size="1" name="idSselPage" name="selPage" onchange="movePage(this.value);">
						<%For xIdx = 1 To xPageMax%>
						<option value="<%= xIdx%>" <%If xIdx = xPage Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>
					/ <% = xPageMax %>ページ）
				</font>
			</td>
		</tr>
		</table>
	</td>
	<td WIDTH="90px" HEIGHT="25px" ALIGN="left" VALIGN="center">
		<input type="button" value="次のデータ" name="btnNext" onclick="moveNext();" style="HEIGHT: 23px; WIDTH: 80px; visibility:<% =xVisibleBtnNext %>">
	</td>
	<td WIDTH="230px" HEIGHT="25px" ALIGN="left" VALIGN="center">
		<font color="red">◆相場品以外は出荷確定分のみ更新<br>◆赤字の単価：異なる単価の伝票有</font>
	</td>
</tr>
</table>

<!--明細フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table WIDTH="750px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" BORDERCOLOR="<% = REFER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = REFER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="24px">
	<td WIDTH="90px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">業者食材ｺｰﾄﾞ</font></td>
	<td WIDTH="230px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">業者食材名</font></td>
	<td WIDTH="120px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">規格</font></td>
	<td WIDTH="50px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">相場品</font></td>
	<td WIDTH="70px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">前回納品<br>単価</font></td>
	<td WIDTH="70px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">現在伝票<br>単価</font></td>
	<%If agintTaisyou = "1" Then %>
	<td WIDTH="70px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">ﾏｽﾀ<br>単価</font></td>
	<%End if %>		
	<td WIDTH="80px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">変更後<br>単価</font></td>
	<td WIDTH="40px"  ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">対象<br>行数</font></td>
</tr>
<form action="list.asp" method="post" name="frmList" target="fraList" onsubmit="return false">
<%
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	'取得レコード分のHTML出力
	For xIdx = 0 To UBound(agWorkData,2)
		'相場品区分名の取得
		Select Case agWorkData(3,xIdx)
		Case "2"
			xstrSoubahinKbn = "相場品"
		Case Else
			xstrSoubahinKbn = "&nbsp;"
		End Select
		'前回単価の取得
		If Not(afGetZenkaiTanka(xIdx,xstrZenTankaColor,xstrZenTankaValue)) Then
			Exit Sub
		End If
		'今回単価の取得
		If Not(afGetKonkaiTanka(xIdx,xstrKonTankaColor,xstrKonTankaValue)) Then
			Exit Sub
		End If

%>
<tr BGCOLOR="<% = REFER_TABLE_FIELD %>">
	<!--業者食材CD-->
	<td align="right">
		<% = agWorkData(0,xIdx) %>
		<input type="hidden" name="hidGSyokuCD<%=xIdx%>" value ="<% = agWorkData(0,xIdx) %>">
	</td>
	<!--業者食材名-->
	<td align="left">
		<% =agWorkData(1,xIdx) %>&nbsp;
	</td>
	<!--規格-->
	<td align="left">
		<% =agWorkData(2,xIdx) %>&nbsp;
	</td>
	<!--相場品区分名-->
	<td align="center">
		<% =xstrSoubahinKbn %>
		<input type="hidden" name="hidSoubaKbn<%=xIdx%>" value ="<% = agWorkData(3,xIdx) %>">
	</td>
	<!--前回単価-->
	<td align="right">
		<font color="<% =xstrZenTankaColor %>"><% =xstrZenTankaValue %></font>
	</td>
	<!--今回単価-->
	<td align="right">
		<font color="<% =xstrKonTankaColor %>"><% =xstrKonTankaValue %></font>
	</td>
	<%If agintTaisyou = "1" Then%>
	<!--ﾏｽﾀ単価-->
	<td align="right">
		<% =FormatNumber(cdbl(agWorkData(25,xIdx)),2,-1,0,-1) %>&nbsp;
	</td>
	<%End if %>
	<input type="hidden" name="hidMstTanka<%=xIdx%>" value ="<% = agWorkData(25,xIdx) %>">
	<!--変更後単価-->
	<td align="right">
		<input type="text" name="txtHenTanka<%=xIdx%>" value ="<% = agWorkData(6,xIdx) %>" maxlength="10" style="ime-mode:disabled; text-align:right; WIDTH:80px" onchange="parent.fraTitle.document.frmKensaku.hidTanChgFlg.value=1;">
	</td>
	<!--対象行数-->
	<td align="right"><% =agWorkData(7,xIdx) %>
	</td>
	<input type="hidden" name="hidWKKigyoCd<%=xIdx%>"   value="<%=agWorkData(8,xIdx)%>">
	<input type="hidden" name="hidWKShiireCd<%=xIdx%>"  value="<%=agWorkData(9,xIdx)%>">
	<input type="hidden" name="hidKSyokuCD<%=xIdx%>"    value="<%=agWorkData(10,xIdx)%>">
	<input type="hidden" name="hidWKHKTanka<%=xIdx%>"   value="<%=agWorkData(11,xIdx)%>">
	<input type="hidden" name="hidWKHSTanka<%=xIdx%>"   value="<%=agWorkData(12,xIdx)%>">
	<input type="hidden" name="hidWKZHKTanka<%=xIdx%>"  value="<%=agWorkData(13,xIdx)%>">
	<input type="hidden" name="hidWKZHSTanka<%=xIdx%>"  value="<%=agWorkData(14,xIdx)%>">
	<input type="hidden" name="hidWKGHKTanka<%=xIdx%>"  value="<%=agWorkData(15,xIdx)%>">
	<input type="hidden" name="hidWKGHSTanka<%=xIdx%>"  value="<%=agWorkData(16,xIdx)%>">
	<input type="hidden" name="hidWKGZHKTanka<%=xIdx%>" value="<%=agWorkData(17,xIdx)%>">
	<input type="hidden" name="hidWKGZHSTanka<%=xIdx%>" value="<%=agWorkData(18,xIdx)%>">
</tr>
<%Next%>
<input type="hidden" name="selKensu"         value="<%=request("selKensu")%>">
<input type="hidden" name="hidKensu"         value="<%=xIdx%>">
<input type="hidden" name="hidNowYMDHNS"     value="<% =agstrCreateDateTime %>">
<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou") %>">
<input type="hidden" name="hidRcdNumber"     value="<% =agRcdNumber %>">
<input type="hidden" name="hidPhase"         value="0">
<input type="hidden" name="hidKigyoCd"       value="<%=agintKigyoCd%>">
<input type="hidden" name="hidTenpoCd"       value="<%=agintTenpoCd%>">
<input type="hidden" name="hidselKigyo"      value="<%=aglngSelectKigyo%>">
<input type="hidden" name="hidDate"          value="<%=agstrDate%>">
<input type="hidden" name="hidMst"           value="0">
<input type="hidden" name="hidTaisyou"       value="<%=Request("hidTaisyou") %>">
</form>
</table>
</body>
</html>
<%
	
	Call cfCloseDatabase
	
End Sub


Sub asWaitGetShoridata()
'************************************************************************
'*  関数名      : asWaitGetShoridata()
'*  版数        : 001
'*  機能概要    : 更新押下後の待ち合わせHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
%>
<body OnLoad="CommandWait();">
<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=list.asp?hidPhase=3&hidNowYMDHNS=<% =agstrCreateDateTime %>">
<table width="100%" height="100%">
<tr valign="middle">
	<td>
		<center>
		<form name="frmState" action="list.asp" target="fraList" method="post">
			<font color="blue">１０秒おきに自動的に更新されます。</font>
			<table width="300px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
			 bordercolor="<% = WORK_TABLE_BORDERCOLOR %>"
			 bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>"
			 bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
			<tr height="40px">
				<td nowrap width="300px" bgcolor="LightGreen">
					<font color="DarkGreen"><b><marquee>更新処理中 ～ しばらくおまちください</marquee></b></font>
				</td>
			</tr>
			</table>
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidNowYMDHNS" value="<%=agstrCreateDateTime%>">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub


'************************************************************************
'*  関数名      : asTimerHtmlCommentStart()
'*  関数名      : asTimeCheckPoint(apMsg)
'*  関数名      : asTimerHtmlCommentEnd()
'*  機能概要    : 性能調査用
'************************************************************************
Dim agTimerFirst	'処理開始基点秒数
Dim agBuffer		'文字列バッファ
Sub asTimerHtmlCommentStart
	If USE_TIMER Then
		agTimerFirst = Timer
		agBuffer = vbCRLF & "<!-- Timer : 計測START -->"
	End If
End Sub
Sub asTimeCheckPoint(apMsg)
Dim apTime
	If USE_TIMER Then
		apTime = Timer - agTimerFirst
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : " & Right("         " & FormatNumber(apTime,2),9) & " : " & apMsg & " -->"
	End If
End Sub
Sub asTimerHtmlCommentEnd
	If USE_TIMER Then
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : 計測END -->" & vbCRLF
		Response.Write agBuffer
	End If
End Sub



Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
	Dim apstrMsg
	Dim apstrInitialize

	Select Case apintMsgCd
		Case STATE_UPDATE_END
			apstrMsg = "更新処理が完了しました"
		Case STATE_UPDATE_NONE
			apstrMsg = "更新対象伝票はありませんでした"
		Case STATE_UPDATE_END2
			apstrMsg = "更新処理が完了しました<br>未出荷データは更新対象外です"
		Case STATE_UPDATE_ERR
			apstrMsg = "更新処理でエラーが発生しました<br>一部のデータ更新はキャンセルされました<br>時間を置いて再度実行して下さい"
		Case 200
			apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
		Case Else
			If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
				apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
			ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
				apstrMsg = "検索データはありませんでした"
			Else
				apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
			End If
	End Select
	
%>
<body onload="CommandRedrawNone()">
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP ALIGN="center">
		<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
	</td>
</tr>
</table>
<%
'未使用かもしれないが、既存互換で処理を残す
If (apintMsgCd >= 0 And apintMsgCd < 1000) Then
%>
<form name="frmState" action="list.asp" target="fraList" method="post">
	<input type="hidden" name="hidPhase" value="3">
	<input type="hidden" name="hidNowYMDHNS" value="<%=agstrCreateDateTime%>">
</form>
<%
End if
%>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>

