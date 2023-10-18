<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 請求書のプレビュー画面を表示
'*  備考        : ★呼び出されるパターンは以下の３通りの模様
'*              : １．gdr060のコマンド部の「発行」ボタン押下
'*              : ２．gdr060の「再発行」で一覧表示後、明細画面で「ﾌﾟﾚﾋﾞｭｰ」ボタン押下
'*              : ３．gdr100の「検索」で一覧表示後、明細画面で「ﾌﾟﾚﾋﾞｭｰ」ボタン押下
'*              : ★それぞれの違いは以下の通り
'*              : １．hidHakkoKbn=0
'*              : ２．hidHakkoKbn=1
'*              : ３．hidHakkoKbn=1 & hidWebFlg=1
'*  更新履歴    : 2006/01/17   Ver 001 版数を001とする  by toho大森
'*              : Rev 7.3.16   アスピット請求対応  by 飯塚
'*              : Rev 7.6.15   1ページの最大明細行数の公倍数分行数がある場合に
'*              :              明細行が全て空白のページが出力されてしまう不具合に対応 by 安倍
'*              : Rev 9.4.24   アスピット請求改善 by 田中
'*              : Rev 10.1.7   前月再計算差額がない明細は出力しないように修正 by 鈴木
'*              : Rev 10.8.10  個別設定の出力を請求書名がある場合上位マスタを参照しないように変更 by 山村
'*              : Rev 10.10.19 出力条件・優先順位を検索条件に追加 by 田中
'*              : Rev 11.3.10  前月と通過額に差がある場合に請求額に差がなくても表示するように修正
'*              :              請求個別マスタの課金区分が請求マスタと異なる場合の表示内容改善 by 鈴木
'*              : Rev 11.4.4  「0円のみ」を表示する場合に出ていなかったﾊﾞｸﾞ修正 by 土井
'*              : Rev 11.5.30  Web発行ﾁｪｯｸ時に個別設定が加味されていなかったﾊﾞｸﾞ修正 by 土井
'*              : Rev 15.7.22  No.15_024 請求業務改善対応 by 森川
'*              : Rev 15.8.19  No.15_024 請求業務改善(二次) 検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 19.9.24  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 23.7.13 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) 適格請求書開始日取得 by 山下
'************************************************************************
'デバッグログ用
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = "gdr060"
    Dim apintErrCd			        'エラー処理コード
	Dim apstrSessionID		        'ｾｯｼｮﾝID
	Dim apstrWkTime			        '作成日時
	Dim apstrSysDate		        'ｼｽﾃﾑ日付
	Dim apintHakkoKbn		        '発行区分
	Dim aglngKigyoKbn		        '企業区分
	Dim agstrSeiYMF			        '開始請求対象月
	Dim agstrSeiYMT			        '終了請求対象月
	Dim aglngKigyoCdF		        '開始企業CD
	Dim aglngKigyoCdT		        '終了企業CD
    Dim apintTenpoCd_From           '入力店舗/営業所コードFROM
    Dim apintTenpoCd_To             '入力店舗/営業所コードTo
	Dim aglngSeiNoF			        '開始請求書番号
	Dim aglngSeiNoT			        '終了請求書番号
	Dim agstrKigyoNM		        '企業名称
	Dim agintZeroFlg		        '０円を含む
	Dim apintZeroNomiFlg	        '０円のみ	Rev 11.4.4 add
	Dim agintWebFukumuFlg	        'WEB発行含む
	Dim agintWebNomiFlg		        'WEB発行のみ
    Dim apintCahngeMstFlg           '請求マスタに変更ありのみ
    Dim apstrMstChangeKikan_From    '請求マスタ変更期間(From)
    Dim apstrMstChangeKikan_To      '請求マスタ変更期間(To)
    Dim apintDifferenceOfDepositFlg '入金差異ありのみ
    Dim apintAutomaticWithdrawalFlg '自動引落分のみ
    Dim apintBankTransferFlg        '振込のみ
	Dim agintYusenzyuni		        '優先順位
    Dim apstrReducedTaxRateStartDate'[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]
    Dim apstrInvoiceStartDate       '[M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]
    Dim apstrOrderNum               '[M_ｺﾝﾄﾛｰﾙ].[発注登録番号]
    Dim apintLayoutFormatType       'レイアウト新旧情報（-1:未判定、0:旧フォーマット、1:軽減税率対応の新フォーマット、2:適格請求書対応の新フォーマット）
    apintLayoutFormatType = -1


%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<title>請求書　プレビュー</title>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function asCloseWin()
{
    top.window.close();
}

function ajButtonOn()
{
	<%if CStr(Request("hidWebFlg"))<>"1" then %>
	window.opener.parent.fraCommand.imgHakko.removeAttribute("disabled");
	window.opener.parent.fraCommand.imgHakko.src="images/Hakko.gif";
	window.opener.parent.fraCommand.imgSaihakko.removeAttribute("disabled");
	window.opener.parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
	<%end if%>
	if (<%=Request("hidHakkoKbn")%> == 1){
		window.opener.parent.fraMeisai.frmIchiran.btnUp.disabled=false;
	}
}

function ajButtonOn2()
{
	<%if CStr(Request("hidWebFlg"))<>"1" then %>
	window.opener.parent.fraCommand.imgHakko.setAttribute("disabled", true);
	window.opener.parent.fraCommand.imgHakko.src="images/hakko_disable.gif";
	window.opener.parent.fraCommand.imgSaihakko.setAttribute("disabled", true);
	window.opener.parent.fraCommand.imgSaihakko.src="images/saihakko_disable.gif";
	<%end if%>
	if (<%=Request("hidHakkoKbn")%> == 1){
		window.opener.parent.fraMeisai.frmIchiran.btnUp.disabled=true;
	}
}

//-->
</script>
<%
	'主処理
	Call asMain
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*            : Rev 15.7.22 請求業務改善対応 by 森川
'*            : Rev 15.8.19 請求業務改善（二次）検索条件追加、請求マスタ履歴保持対応 by 森川
'*            : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'*            : Rev 23.7.13 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) 適格請求書開始日取得 by 山下
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'******* 進捗バー 初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'呼出元画面のボタンを非活性化
%>
<script language="javascript">
<!--
ajButtonOn2();
//-->
</script>
<%
	
	'前画面引継値の取得
	apstrSessionID    = CStr(Request("hidSessionId"))		'ｾｯｼｮﾝID
	apstrWkTime       = CStr(Request("hidWkTime"))			'作成日時
	apintHakkoKbn     = CStr(Request("hidHakkoKbn"))		'発行区分
	aglngKigyoKbn     = CStr(Request("hidKigyoKbn"))		'企業区分
	agstrSeiYMF       = CStr(Request("hidSeiYMF"))			'開始請求対象月
	agstrSeiYMT       = CStr(Request("hidSeiYMT"))			'終了請求対象月
	aglngKigyoCdF     = CStr(Request("hidKigyoCdF"))		'開始企業CD
	aglngKigyoCdT     = CStr(Request("hidKigyoCdT"))		'終了企業CD
    'FROM,TOの入力が片方の場合は、一致検索になるように値をセット
    If aglngKigyoCdF <> "" And aglngKigyoCdT = "" Then
        aglngKigyoCdT = aglngKigyoCdF
    ElseIf aglngKigyoCdF = "" And aglngKigyoCdT <> "" Then
        aglngKigyoCdF = aglngKigyoCdT
    End If
    If aglngKigyoKbn = "6" Then
        'ﾒｰｶｰを検索した場合、店舗コードの入力を無視する
        apintTenpoCd_From = ""
        apintTenpoCd_To = ""
    Else
        apintTenpoCd_From   = Trim(CStr(Request("hidTenpoCdF"))) '開始店舗CD
        apintTenpoCd_To     = Trim(CStr(Request("hidTenpoCdT"))) '終了店舗CD
        'FROM,TOの入力が片方の場合は、一致検索になるように値をセット
        If apintTenpoCd_From <> "" And apintTenpoCd_To = "" Then
            apintTenpoCd_To = apintTenpoCd_From
        ElseIf apintTenpoCd_From = "" And apintTenpoCd_To <> "" Then
            apintTenpoCd_From = apintTenpoCd_To
        End If
    End If
    aglngSeiNoF                 = CStr(Request("hidSeiNoF"))			'開始請求書番号
	aglngSeiNoT                 = CStr(Request("hidSeiNoT"))			'終了請求書番号
    'FROM,TOの入力が片方の場合は、一致検索になるように値をセット
    If aglngSeiNoF <> "" And aglngSeiNoT = "" Then
        aglngSeiNoT = aglngSeiNoF
    ElseIf aglngSeiNoF = "" And aglngSeiNoT <> "" Then
        aglngSeiNoF = aglngSeiNoT
    End If
	agstrKigyoNM                = CStr(Request("hidKigyoNM"))			            '企業名称
	agintZeroFlg                = CStr(Request("hidZero"))			                '０円を含む
	apintZeroNomiFlg            = CStr(Request("hidZeroNomi"))		                '０円のみ	Rev 11.4.4 add
	agintWebFukumuFlg           = CStr(Request("hidWebHakkouFukumu"))	            'WEB発行含む
	agintWebNomiFlg             = CStr(Request("hidWebHakkouNomi"))	                'WEB発行のみ
    apintCahngeMstFlg           = CStr(Request("hidChangeMst"))	                    '請求マスタに変更ありのみ
    apstrMstChangeKikan_From    = CStr(Request("hidChangeMstKikanF"))               '変更期間（From）
    apstrMstChangeKikan_To      = CStr(Request("hidChangeMstKikanT"))               '変更期間（To）
	apintDifferenceOfDepositFlg = CStr(Request("hidDiffDeposit"))	                '入金差異ありのみ
    apintAutomaticWithdrawalFlg = CStr(Request("hidAutoWithdraw"))	                '自動引落分のみ
    apintBankTransferFlg        = CStr(Request("hidBankTransfer"))	                '振込のみ
    agintYusenzyuni             = CStr(Request("hidYusenzyuni"))		            '優先順位
	apstrSysDate                = cfSetDatetime()
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")" , "Error", "gdr060")
		apintErrCd = 99
		Call asDisplayMsg()
		Exit Sub
	End If
	
	'操作監視履歴に開始時間を登録
	If (PG_KANSHI="ON") Then
		If Not afInsertKansiRirekiStart() Then
			Call asDisplayMsg()
			Call cfCloseDataBase
			Exit Sub
		End If
	End If

    '[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日].[適格請求書開始日],[発注登録番号]を取得
    If Not afGetReducedTaxRateStartDate() Then
        Call asDisplayMsg()
        Call cfCloseDataBase
        Exit Sub
    End If

	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	apintErrCd = 0
	Call afCreateWk

    If apintErrCd = 0 Then
		If Not afOpenRpt() Then
			Call asDisplayMsg()
			Call cfCloseDataBase
			Exit Sub
		End If
    End If
	
	'DB接続解除
	Call cfCloseDataBase
	
End Sub

Function afGetReducedTaxRateStartDate()
'************************************************************************
'*  関数名    : Function afGetReducedTaxRateStartDate() 
'*  機能概要  : [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日],[適格請求書開始日],[発注登録番号]を取得
'*  引数      : 無し
'*  戻り値    : True:成功 False:失敗
'*  備考      : 無し
'*  更新履歴  : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'*            : Rev 23.7.13 適格請求書開始日と発注登録番号追加 by 山下
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xDate()
    
    afGetReducedTaxRateStartDate = False
    
    xSql = "SELECT [軽減税率開始日],CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111),[発注登録番号] FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    Call csWriteDebugLog("afGetReducedTaxRateStartDate(crw.asp)", "【SQL】" & xSql)
    
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xCnt, xDate, False)
    Case SQL_SUCCESS
        'OK
        apstrReducedTaxRateStartDate = CStr(xDate(0,0))
        apstrInvoiceStartDate = CStr(xDate(1,0))
        apstrOrderNum = CStr(xDate(2,0))
        apstrReducedTaxRateStartDate = CStr(apstrReducedTaxRateStartDate)
    Case Else
        'SQL_DATA_NONE,SQL_NG
        apintErrCd = 99
        Call csOutputLogTxt(err.number, "afGetReducedTaxRateStartDate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gdr060")
        Exit Function
    End Select
    
    afGetReducedTaxRateStartDate = True
    
End Function
%>

<%
Function afInsertKansiRirekiStart()
'************************************************************************
'*  関数名　　: function afInsertKansiRirekiStart() 
'*  版数　　　: 001
'*  機能概要　: WZ_操作監視履歴に開始時間を登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 企業CD、店舗CDがNULLの場合があり共通関数が使用不可のため
'*  更新履歴　: 2010/04/09 Ver 001 afCreateWkから外部関数化 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afInsertKansiRirekiStart = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO WZ_操作監視履歴 "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ProgramId"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & ") VALUES ("
    xSql = xSql & "       '" & SESSION.SessionID   & "'"
    xSql = xSql & "     , '" & cfSetDatetime() & "'"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , '" & SESSION("PROCID")   & "'"
    xSql = xSql & "     , '" & Session("LogonID")  & "'"
	xSql = xSql & ")"
    Call csWriteDebugLog("afInsertKansiRirekiStart(crw.asp)", "【SQL】" & xSql)
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertKansiRirekiStart(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
		Exit Function
	End If
	
	afInsertKansiRirekiStart = True
End Function
%>


<%
Function afGetSeiCtrlMstData(ByVal vstrSeikyusyoNumber, ByRef rSeikyuCtrlData())
'************************************************************************
'*  関数名　　: function afGetSeiCtrlMstData() 
'*  機能概要　: 請求コントロールマスタデータを取得する
'*  引数　　　: ByVal vstrSeikyusyoNumber：請求書番号(IN)
'*      　　　: ByRef rSeikyuCtrlData：請求コントロールマスタデータ(OUT)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: D_請求書履歴.締日に対応するデータを取得するためafCreateWk内で呼び出すよう変更(Rev 15.8.19)
'*  更新履歴　: 2010/04/09 Ver 001 afCreateWkから外部関数化 by 鈴木
'*            : Rev 15.8.19 請求業務改善（二次）検索条件追加、請求マスタ履歴保持対応 by 森川
'************************************************************************
	Dim xSql
    Dim xintCnt
	
	
	afGetSeiCtrlMstData = False
	
	'請求書ヘッダの情報取得
	xSql = ""
	xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ1, D_請求ｺﾝﾄﾛｰﾙ.問合せ1)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ2, D_請求ｺﾝﾄﾛｰﾙ.問合せ2)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ3, D_請求ｺﾝﾄﾛｰﾙ.問合せ3)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ4, D_請求ｺﾝﾄﾛｰﾙ.問合せ4)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ5, D_請求ｺﾝﾄﾛｰﾙ.問合せ5)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.問合せ6, D_請求ｺﾝﾄﾛｰﾙ.問合せ6)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.口座情報1, D_請求ｺﾝﾄﾛｰﾙ.口座情報1)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.口座情報2, D_請求ｺﾝﾄﾛｰﾙ.口座情報2)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.口座情報3, D_請求ｺﾝﾄﾛｰﾙ.口座情報3)"
    xSql = xSql & ",ISNULL(D_請求ｺﾝﾄﾛｰﾙ履歴.口座情報4, D_請求ｺﾝﾄﾛｰﾙ.口座情報4)"
    xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "  LEFT JOIN D_請求書履歴 "
    xSql = xSql & "  ON D_請求書履歴.請求書番号 = '" & vstrSeikyusyoNumber & "'"
    xSql = xSql & "  LEFT JOIN D_請求ｺﾝﾄﾛｰﾙ履歴 "
    xSql = xSql & "  ON D_請求ｺﾝﾄﾛｰﾙ履歴.開始年月日 <= D_請求書履歴.締日"
    xSql = xSql & "  AND D_請求ｺﾝﾄﾛｰﾙ履歴.終了年月日 >= D_請求書履歴.締日"
    xSql = xSql & " WHERE D_請求ｺﾝﾄﾛｰﾙ.ID = 0 "
    Call csWriteDebugLog("afGetSeiCtrlMstData(crw.asp)", "【SQL】" & xSql)
	'SQL実行
	Select case cfMkArraySearchData(xSql, xintCnt, rSeikyuCtrlData, False)
		Case SQL_NG
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetSeiCtrlMstData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gdr060")
		    Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 10
			Exit Function
	End Select
	
	afGetSeiCtrlMstData = True
End Function
%>


<%
Function afCreateWk()
'************************************************************************
'*  関数名      : function afCreateWk() 
'*  機能概要    : WK作成
'*  引数        : 無し
'*  戻り値      : 無し ※後続処理では「apintErrCd」で処理制御
'*  備考        : 当関数内に処理を詰め込みすぎの為、以下にメモを残す
'*              : １．再発行の場合、[WD_請求書再発行]から対象請求番号を取得
'*              : ２．再発行の場合さらに、レイアウト新旧判断
'*              : ３．請求月別ループ処理の開始（４～17）
'*              : ４．請求情報のリストを取得
'*              : ４－１．データ無し時→次の請求月を処理…16へ
'*              : ４－２．データあり時→後続処理へ…５へ
'*              : ５．請求書番号単位のループ処理の開始（６～15）
'*              : ６．レイアウト新旧判断
'*              : ７．前月再計算の請求差額計を取得（※判断用）
'*              : ８．前月請求差額が0の場合、前月通過差額の存在チェック（※判断用）
'*              : ９．表示明細数の取得
'*              : 10．[SVD_請求書]または、[SVD_請求書k]へのレコード登録処理
'*              : 11．空白行登録処理（必要な行数ループで実施）
'*              : 12．明細行数取得処理
'*              : 13．ページ番号採番処理（２ページ以上の場合に、１行ずつループで実施）
'*              : 14．総件数の積み上げ
'*              : 15．請求書番号単位のループ処理の終了
'*              : 16．次月へ進める
'*              : 17．請求月別ループ処理の終了
'*              : 18．管理者請求機能の場合、[D_請求書履歴].[発行ﾌﾗｸﾞ]を更新
'*              : 19．非管理者ユーザの操作の場合、[D_WEB請求発行]に登録
'*              : 
'*              : ※戻り値が無いのはおかしい、処理成否を返却すべきだった
'*              : ※この関数内にSQL文を書くべきでなく、SQL発行は全て別関数とするべきだった
'*              : ※４で、請求書番号に紐づく情報を集めまくっているが、請求書番号だけを集めるか、
'*              :   請求書番号単位の中間ワークを作成した方が良かった気がする
'*              : ※11～13は、SVFのページブレーク機能を使用すれば不要な処理
'*              : ※14は、使用しない変数なので不要な処理
'*              : ※18～19は、afCreateWk()内ではなく、別関数とするべきだった
'*              : ※19は、INSERT INTO ～ SELECT ～ WHERE NOT EXISTS ～で書けばループ不要な１ＳＱＬ
'*              : 
'*  更新履歴    : 2006/01/17 Ver 001 版数を001とする  by toho大森
'*              : Rev 7.3.16   アスピット請求対応 エラーログ出力追加  by 飯塚
'*              : Rev 10.1.7   前月再計算差額がない明細は出力しないように修正 by 鈴木
'*              : Rev 11.5.30  Web発行ﾁｪｯｸ時に個別設定が加味されていなかったﾊﾞｸﾞ修正 by 土井
'*              : Rev 15.7.22  請求業務改善対応 by 森川
'*              : Rev 15.8.19  請求業務改善（二次）検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 19.9.24  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 23.7.13 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'************************************************************************
'----------
'   定義
'----------
Dim xSQL
Dim aglngSeiNo()		'選択中請求書番号
Dim agintSeiNoCnt		'選択中請求書番号件数
Dim apstrSeiNo			'選択中請求書番号の連結文字列(SQLのIN句用)

Dim apintData()			'選択データ
Dim apintMeisaiCnt		'件数
Dim agstrsql            'SQL文

Dim intKigyoCd			'企業CD
Dim intDenpyo			'伝票番号
Dim numIdx				'ループカウンタ
Dim numStart			'開始文字位置
Dim ix					'ループカウンタ(文字型)
Dim i
Dim idx
Dim idx2
Dim xPage
Dim xTempArray()
Dim xTempCount

Dim agvalSeikyusyoData()'請求書データ保存配列
Dim agintSeikyusyoCnt	'請求書データ保存配列・件数
Dim agvalSeikyuMeiData()'請求書明細データ保存配列
Dim agintSeikyuMeiCnt	'請求書明細データ保存配列・件数

'請求コントロールマスタデータ保持変数
Dim xvalSeiCtrlData()

Dim lngKensuu			'INSERT件数
Dim lngKensuuT			'INSERT総件数
Dim lngMeisaiCnt		'請求書明細表示件数
Const clngKMeisaiCnt = 22'企業請求書明細表示件数
Const clngGMeisaiCnt = 21'業者請求書明細表示件数
Const clngMMeisaiCnt = 21'ﾒｰｶｰ請求書明細表示件数

Dim apstrTblNm

Dim apstrSeiYMDF		'開始請求対象月末日
Dim apstrSeiYMDT		'終了請求対象月末日
Dim aplngSeiMonths		'請求対象月数
Dim apstrSeiYMD			'請求対象月末日(ループ用)
Dim aplngSimeIDF		'開始締ID(企業区分&請求対象月&末日)
Dim aplngSimeIDT		'終了締ID(企業区分&請求対象月&末日)
Dim aplngSimeID			'締ID(ループ用)
Dim xstrDepositYMD      '入金合計金額集計日（システム日付の前月末日）

Dim apstrValue			'請求書明細データ件数

Dim xstrBorderDate0     '前月旧税率境界日付
Dim xstrBorderDate1     '前月旧税率境界日付
Dim xstrBorderDate2     '前月旧税率境界日付

Dim xWHERE

	On Error Resume Next
	

	apstrSeiYMDF = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,agstrSeiYMF & "/01"))))	'開始請求対象月末日
	apstrSeiYMDT = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,agstrSeiYMT & "/01"))))	'終了請求対象月末日
	aplngSeiMonths = DATEDIFF("m",apstrSeiYMDF,apstrSeiYMDT)
	aplngSimeIDF = aglngKigyoKbn & LEFT(agstrSeiYMF,4) & MID(agstrSeiYMF,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,agstrSeiYMF & "/01")),2)	'開始締ID
	aplngSimeIDT = aglngKigyoKbn & LEFT(agstrSeiYMT,4) & MID(agstrSeiYMT,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,agstrSeiYMT & "/01")),2)	'終了締ID
	
    xstrDepositYMD = cfGetLastDate(DateAdd("m", -1, Date()))    '入金合計金額集計日

    xstrBorderDate0 = CStr(DATEADD("m", 1, apstrReducedTaxRateStartDate))
    xstrBorderDate1 = CStr(DATEADD("m", 6, apstrReducedTaxRateStartDate))
    xstrBorderDate2 = CStr(DATEADD("m", 12, apstrReducedTaxRateStartDate))

	'----------
	'   処理
	'----------
	If aglngKigyoKbn = "3" Then
        apstrTblNm = "企業"
    ElseIf aglngKigyoKbn = "2" Then
        apstrTblNm = "仕入先"
    Else
        apstrTblNm = "ﾒｰｶｰ"
    End If
	

	'再発行の場合のみ、ワークから対象請求番号を取得
	If apintHakkoKbn = "1" Then
		'対象請求書番号の取得
		xSQL = ""
		xSQL = xSQL & "SELECT 請求書番号"
		xSQL = xSQL & "  FROM WD_請求書再発行 "
		xSQL = xSQL & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSQL = xSQL & "   AND 作成日時 = '" & apstrWkTime & "'"
		xSQL = xSQL & "   AND 選択ﾌﾗｸﾞ = 1 "
        Call csWriteDebugLog("afCreateWk-1(crw.asp)", "【SQL】" & xSQL)

		Select Case cfMkArraySearchData(xSQL, agintSeiNoCnt, aglngSeiNo, False)
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintErrCd = 1
				Call asDisplayMsg
				Exit Function
			Case SQL_NG
			    apintErrCd = 99
				Call asDisplayMsg
				Call csOutputLogTxt(err.number, "afCreateWk-1(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
			    Exit Function
		End Select

		For idx = 0 To UBound(aglngSeiNo, 2)
			apstrSeiNo = apstrSeiNo & "'" & aglngSeiNo(0,idx) & "',"
		Next
		'最終文字のカット
		apstrSeiNo = left(apstrSeiNo,len(apstrSeiNo)-1)
        
        'レイアウト新旧判断
        xSQL = ""
        xSQL = xSQL & "SELECT"
        'レイアウト判断（-1:未判定、0:旧フォーマット、1:軽減税率対応フォーマット、2:適格請求書対応フォーマット）
        xSQL = xSQL & " DISTINCT CASE WHEN [締日] >= '" & apstrInvoiceStartDate & "' THEN 2 "
        xSQL = xSQL & " WHEN [締日] >= '" & apstrReducedTaxRateStartDate & "' THEN 1 "
        xSQL = xSQL & " ELSE 0 END AS レイアウト新旧情報"
        xSQL = xSQL & " FROM [D_請求書履歴] WITH(NOLOCK)"
        xSQL = xSQL & " WHERE [請求書番号] IN (" & apstrSeiNo & ")"
        Call csWriteDebugLog("afCreateWk-2(crw.asp)", "【SQL】" & xSQL)
        
        Select Case cfMkArraySearchData(xSQL, xTempCount, xTempArray, False)
        Case SQL_SUCCESS
            'OK
        Case Else
            'SQL_DATA_NONE,SQL_NG
            apintErrCd = 99
            Call csOutputLogTxt(err.number, "afCreateWk-2(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
            Call asDisplayMsg
            Exit Function
        End Select
        
        For idx = 0 To UBound(xTempArray, 2)
            If apintLayoutFormatType = -1 Then
                apintLayoutFormatType = CInt(xTempArray(0,idx))
            Else
                If apintLayoutFormatType <> CInt(xTempArray(0,idx)) Then
                    '新旧フォーマット混在エラー
                    If CInt(xTempArray(0,idx)) = 2 Then
                        apintErrCd = 21
                    Else
                        apintErrCd = 20
                    End If
                    Call csOutputLogTxt(err.number, "afCreateWk-3(crw.asp):新旧フォーマット混在エラー【SQL】" & xSQL, "Error","gdr060")
                    Call asDisplayMsg
                    Exit Function
                End If
            End If
        Next
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	apstrSeiYMD = apstrSeiYMDF	'まずは開始請求対象月末日をセット
	aplngSimeID = aplngSimeIDF	'まずは開始締IDをセット
	
	'▼▼▼▼▼▼▼▼▼▼▼▼ 請求月別ループ処理 ▼▼▼▼▼▼▼▼▼▼▼▼
	For ix = 0 To aplngSeiMonths
		'請求情報のリストを取得
		xSQL = ""
        '================■D_請求の請求書情報■=================
        If ((apintTenpoCd_From = "" And  apintTenpoCd_To = "") or apintTenpoCd_From = "0") Then
        '（店舗/営業所コードFromの指定が無い、もしくは0を指定した場合に取得する）
	        xSQL = xSQL & "SELECT IsNull(D_請求書履歴.郵便番号, D_請求.郵便番号) AS 郵便番号"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.住所1, D_請求.住所1) AS 住所1"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.住所2, D_請求.住所2) AS 住所2"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.部署, D_請求.部署) AS 部署"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.代表者名, D_請求.代表者名) AS 代表者名"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.役職, D_請求.役職) AS 役職"
	        xSQL = xSQL & "     , D_請求書履歴.請求書番号"
	        xSQL = xSQL & "     , D_請求書履歴.締日"
	        xSQL = xSQL & "     , IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0) AS 前月残高 "
	        xSQL = xSQL & "     , D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 AS 当月請求額"
	        xSQL = xSQL & "     , D_請求書履歴.入金予定日"
	        xSQL = xSQL & "     , D_請求書履歴.備考1"
	        xSQL = xSQL & "     , D_請求書履歴.備考2"
	        xSQL = xSQL & "     , D_請求書履歴.備考3"
	        xSQL = xSQL & "     , M_" & apstrTblNm & "." & apstrTblNm & "名称 "
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.社名, D_請求.社名) AS 社名"
	        xSQL = xSQL & "     , D_請求書履歴.課金区分"
	        xSQL = xSQL & "     , D_請求書履歴.前月請求金額"
	        xSQL = xSQL & "     , D_請求書履歴.前月再計算請求金額"
	        xSQL = xSQL & "     , D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 AS 前月課金差額"
	        xSQL = xSQL & "     , IsNull(D_入金.入金金額,0) 入金金額"
	        xSQL = xSQL & "     , IsNull(D_入金.値引金額,0) 値引金額"
	        xSQL = xSQL & "     , IsNull(D_入金.振込手数料金額,0) 振込手数料金額"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.自動引落区分, D_請求.自動引落区分) AS 自動引落区分"
	        xSQL = xSQL & "     , D_請求書履歴.店舗CD"
	        xSQL = xSQL & "     , D_請求書履歴.企業CD"
	        xSQL = xSQL & "     , D_請求.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.得意先CD, IsNull(D_請求.得意先CD,0)) AS 得意先CD"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.請求処理日, '" & Left(apstrSysDate,10) &"') AS 発行日"
            xSQL = xSQL & "     , CASE WHEN [D_請求書履歴].[締日] < CASE [D_請求].[請求期間区分] WHEN 0 THEN '" & xstrBorderDate0 & "' WHEN 1 THEN '" & xstrBorderDate1 & "' WHEN 2 THEN '" & xstrBorderDate2 & "' END"
            xSQL = xSQL & "       THEN 1"
            xSQL = xSQL & "       ELSE 0"
            xSQL = xSQL & "       END AS 前月旧税率フラグ"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率対象合計"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率消費税"
	        xSQL = xSQL & "  FROM D_請求"
	        xSQL = xSQL & "  LEFT JOIN M_" & apstrTblNm
		    If aglngKigyoKbn = "6" Then 'ﾒｰｶｰ
		        xSQL = xSQL & "   ON D_請求.企業CD = M_" & apstrTblNm & ".ASPIT" & apstrTblNm & "CD"
		    Else
		        xSQL = xSQL & "   ON D_請求.企業CD = M_" & apstrTblNm & "." & apstrTblNm & "CD"
		    End If
	        xSQL = xSQL & "  LEFT JOIN"
	        xSQL = xSQL & "       (SELECT *"
	        xSQL = xSQL & "          FROM D_請求書履歴"
	        xSQL = xSQL & "         WHERE D_請求書履歴.企業区分 = " & aglngKigyoKbn
	        xSQL = xSQL & "           AND 締ID = " & aplngSimeID
	        xSQL = xSQL & "           AND 店舗CD = 0"
	        xSQL = xSQL & "       ) D_請求書履歴"
	        xSQL = xSQL & "    ON D_請求.企業区分 = D_請求書履歴.企業区分"
	        xSQL = xSQL & "   AND D_請求.企業CD = D_請求書履歴.企業CD"
	        xSQL = xSQL & "  LEFT JOIN "
		    xSQL = xSQL & "       (SELECT D_入金.企業CD"
		    xSQL = xSQL & "             , D_入金.店舗CD"
		    xSQL = xSQL & "             , D_入金.企業区分"
		    xSQL = xSQL & "             , 請求書番号"
		    xSQL = xSQL & "             , SUM(入金金額) AS 入金金額"
		    xSQL = xSQL & "             , SUM(値引金額) AS 値引金額"
		    xSQL = xSQL & "             , SUM(振込手数料金額) AS 振込手数料金額"
	        xSQL = xSQL & "          FROM D_入金"
	        xSQL = xSQL & "          LEFT JOIN"
	        xSQL = xSQL & "               (SELECT 企業CD"
	        xSQL = xSQL & "                     , 企業区分"
	        xSQL = xSQL & "                     , 店舗CD"
	        xSQL = xSQL & "                     , MAX(締日) 前回締日"
	        xSQL = xSQL & "                  FROM D_請求書履歴"
	        xSQL = xSQL & "                 WHERE D_請求書履歴.企業区分= " & aglngKigyoKbn
	        xSQL = xSQL & "                   AND 締ID < " & aplngSimeID
	        xSQL = xSQL & "                   AND 店舗CD = 0"
	        xSQL = xSQL & "                 GROUP BY"
	        xSQL = xSQL & "                       企業CD, 企業区分, 店舗CD"
	        xSQL = xSQL & "               ) WK_前回締"
	        xSQL = xSQL & "            ON D_入金.企業区分 = WK_前回締.企業区分"
	        xSQL = xSQL & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSQL = xSQL & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSQL = xSQL & "         WHERE (   D_入金.入金日付 <= WK_前回締.前回締日"
	        xSQL = xSQL & "                OR D_入金.対象締年月 IS NULL)"
	        xSQL = xSQL & "           AND D_入金.店舗CD = 0"
	        xSQL = xSQL & "         GROUP BY"
	        xSQL = xSQL & "               D_入金.企業CD, D_入金.店舗CD, D_入金.企業区分, 請求書番号"
	        xSQL = xSQL & "       ) AS D_入金前回"
	        xSQL = xSQL & "    ON D_請求.企業CD = D_入金前回.企業CD"
	        xSQL = xSQL & "   AND D_請求.企業区分 = D_入金前回.企業区分"
            xSQL = xSQL & "  LEFT JOIN "
		    xSQL = xSQL & "       (SELECT D_入金.企業CD"
		    xSQL = xSQL & "             , D_入金.店舗CD"
		    xSQL = xSQL & "             , D_入金.企業区分"
		    xSQL = xSQL & "             , 請求書番号"
		    xSQL = xSQL & "             , SUM(入金金額) AS 入金金額"
		    xSQL = xSQL & "             , SUM(値引金額) AS 値引金額"
		    xSQL = xSQL & "             , SUM(振込手数料金額) AS 振込手数料金額"
            xSQL = xSQL & "          FROM D_入金"
	        xSQL = xSQL & "          LEFT JOIN"
	        xSQL = xSQL & "               (SELECT 企業CD"
	        xSQL = xSQL & "                     , 企業区分"
	        xSQL = xSQL & "                     , 店舗CD"
	        xSQL = xSQL & "                     , MAX(締日) 前回締日"
	        xSQL = xSQL & "                  FROM D_請求書履歴 "
	        xSQL = xSQL & "                 WHERE D_請求書履歴.企業区分= " & aglngKigyoKbn
	        xSQL = xSQL & "                   AND 締ID < " & aplngSimeID
	        xSQL = xSQL & "                   AND 店舗CD = 0"
	        xSQL = xSQL & "                 GROUP BY"
	        xSQL = xSQL & "                       企業CD, 企業区分, 店舗CD"
	        xSQL = xSQL & "               ) WK_前回締"
	        xSQL = xSQL & "            ON D_入金.企業区分 = WK_前回締.企業区分"
	        xSQL = xSQL & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSQL = xSQL & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSQL = xSQL & "         WHERE (   (D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "')"
	        xSQL = xSQL & "                OR D_入金.対象締年月 IS NULL)"
	        xSQL = xSQL & "           AND D_入金.店舗CD=0"
            xSQL = xSQL & "         GROUP BY"
            xSQL = xSQL & "               D_入金.企業CD, D_入金.店舗CD, D_入金.企業区分, 請求書番号"
            xSQL = xSQL & "       ) AS D_入金"
            xSQL = xSQL & "    ON D_請求.企業CD = D_入金.企業CD"
            xSQL = xSQL & "   AND D_請求.企業区分 = D_入金.企業区分"
	        xSQL = xSQL & "  LEFT JOIN"
	        xSQL = xSQL & "       (SELECT D_請求書履歴.企業区分"
	        xSQL = xSQL & "             , D_請求書履歴.企業CD"
	        xSQL = xSQL & "             , D_請求書履歴.店舗CD"
	        xSQL = xSQL & "             ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                        D_請求書履歴.計算列_標準税率対象合計 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.当月請求金額 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                        D_請求書履歴.計算列_標準税率消費税 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.当月消費税 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                    0 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.前月課金差額 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                    0 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.前月課金税差額 "
	        xSQL = xSQL & "                    End )) AS 前月残高 "
	        xSQL = xSQL & "          FROM D_請求書履歴"
	        xSQL = xSQL & "         WHERE D_請求書履歴.締日 < '" & apstrSeiYMD & "'"
	        xSQL = xSQL & "           AND 店舗CD = 0"
	        xSQL = xSQL & "         GROUP BY"
	        xSQL = xSQL & "               D_請求書履歴.企業区分, D_請求書履歴.企業CD, D_請求書履歴.店舗CD"
	        xSQL = xSQL & "       ) AS WK_請求書履歴 "
	        xSQL = xSQL & "    ON D_請求.企業区分 = WK_請求書履歴.企業区分"
	        xSQL = xSQL & "   AND D_請求.企業CD = WK_請求書履歴.企業CD"
            If apintHakkoKbn="0" And apintDifferenceOfDepositFlg = "1" Then
                '入金差異ありのみ
                '【入金合計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "    SELECT"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "      , SUM(D_入金.入金金額) AS 入金合計金額 "
                xSql = xSql & "    FROM"
                xSql = xSql & "      D_入金 "
                xSql = xSql & "    WHERE"
                xSql = xSql & "      D_入金.店舗CD = 0 "
                xSql = xSql & "      AND D_入金.入金日付 <= '" & xstrDepositYMD & "' "
                xSql = xSql & "    GROUP BY"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "  ) AS D_入金_入金合計 "
                xSql = xSql & "    ON D_請求.企業区分 = D_入金_入金合計.企業区分 "
                xSql = xSql & "    AND D_請求.企業CD = D_入金_入金合計.企業CD "
                '【請求累計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "  	SELECT "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "      ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月請求金額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率消費税 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月消費税 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金差額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金税差額 "
                xSql = xSql & "       End )) AS 請求累計金額 "
                xSql = xSql & "	  FROM D_請求書履歴"
                xSql = xSql & "	  LEFT JOIN D_請求"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴.企業区分"
                xSql = xSql & "	  AND  D_請求.企業CD = D_請求書履歴.企業CD"
                xSql = xSql & "	  WHERE D_請求書履歴.店舗CD = 0"
                'D_請求.請求予定月(0:翌月/1:翌々月/2:翌々々月)の設定から、検索実行時の請求累計金額の累計期間（To）を求める
                xSql = xSql & "	  AND D_請求書履歴.締日 <= LEFT(CONVERT(VARCHAR,DATEADD(month, (D_請求.請求予定月+1)*-1,'" & xstrDepositYMD & "'),111),7) + '/99'"
                xSql = xSql & "	  GROUP BY "
                xSql = xSql & "	  D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "	  ,D_請求.請求予定月"
                xSql = xSql & "	  ) AS D_請求書履歴_請求累計"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴_請求累計.企業区分 "
                xSql = xSql & "    AND D_請求.企業CD = D_請求書履歴_請求累計.企業CD  "
            End If
	        xSQL = xSQL & " WHERE D_請求書履歴.企業区分 = " & aglngKigyoKbn
	        xSQL = xSQL & "   AND 締ID = " & aplngSimeID
		    If (apintHakkoKbn="0") Then
			    '発行
			    xSQL = xSQL & " AND D_請求書履歴.発行ﾌﾗｸﾞ=0 "
			    'コード
                If aglngKigyoCdF <>"" And aglngKigyoCdT <>"" Then
				    xSQL = xSQL & " AND D_請求書履歴.企業CD BETWEEN " & aglngKigyoCdF & " AND " & aglngKigyoCdT
			    End If
			    '請求書番号
			    If aglngSeiNoF <>"" And aglngSeiNoT <>"" Then
				    xSQL = xSQL & " AND CONVERT(numeric,D_請求書履歴.請求書番号) BETWEEN " & aglngSeiNoF & " AND " & aglngSeiNoT
			    End If
                '名称
			    If agstrKigyoNM <>"" Then
				    If aglngKigyoKbn = "3" Then
					    xSQL = xSQL & " AND 企業略称 LIKE '%" & agstrKigyoNM & "%' "
				    ElseIf aglngKigyoKbn = "2" Then
					    xSQL = xSQL & " AND 仕入先略称 LIKE '%" & agstrKigyoNM & "%' "
				    Else
					    xSQL = xSQL & " AND ﾒｰｶｰ略称 LIKE '%" & agstrKigyoNM & "%' "
				    End If
			    End If
			    'ZEROを含まない
			    'Rev 11.4.4 edit
			    'If agintZeroFlg = "0" Then
			    If agintZeroFlg = "0" AND apintZeroNomiFlg = "0" Then
			        xSQL = xSQL & " AND ( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSQL = xSQL & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			        xSQL = xSQL & "       - (IsNull(D_入金.入金金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.値引金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.振込手数料金額,0))"
			        xSQL = xSQL & "       + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSQL = xSQL & "      ELSE "
			        xSQL = xSQL & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			        xSQL = xSQL & "       - (IsNull(D_入金.入金金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.値引金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.振込手数料金額,0))"
			        xSQL = xSQL & "       + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			        xSQL = xSQL & "       + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			        xSQL = xSQL & "   End ) <> 0"
			    End If
			    'Rev 11.4.4 add
			    'ZEROのみ
			    If apintZeroNomiFlg = "1" Then
			        xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSql=xSql & "          IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
				    xSql=xSql & "        - (IsNull(D_入金.入金金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.値引金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.振込手数料金額,0))"
			        xSql=xSql & "        + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSql=xSql & " ELSE "
			        xSql=xSql & "          IsNull(WK_請求書履歴.前月残高_適格請求書,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
				    xSql=xSql & "        - (IsNull(D_入金.入金金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.値引金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.振込手数料金額,0))"
			        xSql=xSql & "        + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
			        xSql=xSql & "        + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			        xSql=xSql & " End ) = 0"
			        xSql=xSql & " AND CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSql=xSql & "          D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSql=xSql & " ELSE "
			        xSql=xSql & "         (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			        xSql=xSql & " End = 0)"
			    End If
			    'WEB発行含む
			    If agintWebFukumuFlg = "0" And agintWebNomiFlg = "0" Then
				    xSQL = xSQL & " AND D_請求.WEB発行 = 0 "
			    End If
			    'WEB発行のみ
			    If agintWebNomiFlg = "1" Then
				    xSQL = xSQL & " AND D_請求.WEB発行 = 1 "
			    End If
                '期間内に請求マスタ変更ありのみ
                If apintCahngeMstFlg = "1" Then
                    xSql=xSql & " AND ("
                    xSql=xSql & "   EXISTS ("
                    '--L_請求マスタ変更日の情報
                    xSql=xSql & "       SELECT *"
                    xSql=xSql & "       FROM L_請求マスタ変更日"
                    xSql=xSql & "       WHERE L_請求マスタ変更日.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND L_請求マスタ変更日.企業CD = D_請求.企業CD"
                    xSql=xSql & "       AND L_請求マスタ変更日.店舗CD = 0"
                    xSql=xSql & "       AND L_請求マスタ変更日.変更日付 BETWEEN '" & apstrMstChangeKikan_From & "' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "   )"
                    xSql=xSql & "   OR EXISTS ("
                    '--D_請求の契約開始日等変更分（請求集計企業の設定があればそちらが対象）
                    xSql=xSql & "       SELECT *"
                    xSql=xSql & "       FROM D_請求 AS TEMP_請求_変更分"
                    xSql=xSql & "       WHERE TEMP_請求_変更分.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND D_請求.企業CD = (CASE WHEN TEMP_請求_変更分.上位企業CD = 0 THEN TEMP_請求_変更分.企業CD ELSE TEMP_請求_変更分.上位企業CD END)"
                    xSql=xSql & "       AND TEMP_請求_変更分.上位店舗CD = 0"
                    xSql=xSql & "       AND ("
                    xSql=xSql & "        TEMP_請求_変更分.契約開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "        OR TEMP_請求_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "       )"            
                    xSql=xSql & "   )"
                    xSql=xSql & " OR EXISTS ("
                    '--D_請求個別の新課金開始日変更分（個別発行なしのもの）
                    xSql=xSql & "       SELECT * "
                    xSql=xSql & "       FROM D_請求個別 AS TEMP_請求個別_変更分"
                    xSql=xSql & "       WHERE TEMP_請求個別_変更分.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND D_請求.企業CD = (CASE WHEN TEMP_請求個別_変更分.上位企業CD = 0 THEN TEMP_請求個別_変更分.企業CD ELSE TEMP_請求個別_変更分.上位企業CD END)"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.上位店舗CD = 0"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.請求書発行区分 = 0"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "   )"
                    xSql=xSql & ")"
                End If
                '入金差異ありのみ
                If apintDifferenceOfDepositFlg = "1" Then
                    xSql=xSql & "       AND IsNull(D_入金_入金合計.入金合計金額,0) <> IsNull(D_請求書履歴_請求累計.請求累計金額,0) "
                End If
                '自動引落分のみ
                If apintAutomaticWithdrawalFlg = "1" And apintBankTransferFlg = "0" Then
                    xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求.自動引落区分) = 1"
                End If
                '振込のみ
                If apintAutomaticWithdrawalFlg = "0" And apintBankTransferFlg = "1" Then
                    xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求.自動引落区分) = 0"
                End If
			    '優先順位
			    If agintYusenzyuni <> "3" Then
				    xSQL = xSQL & " AND D_請求.優先順位 = " & agintYusenzyuni & " "
			    End If
		    Else
			    '再発行
		        xSQL = xSQL & " AND CONVERT(numeric,D_請求書履歴.請求書番号) IN (" & apstrSeiNo & ")"
		    End If
            xSQL = xSQL & " GROUP BY"
            xSQL = xSQL & "       IsNull(D_請求書履歴.郵便番号, D_請求.郵便番号)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.住所1, D_請求.住所1)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.住所2, D_請求.住所2)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.部署, D_請求.部署)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.代表者名, D_請求.代表者名)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.役職, D_請求.役職)"
            xSQL = xSQL & "     , D_請求書履歴.請求書番号"
            xSQL = xSQL & "     , D_請求書履歴.締日"
            xSQL = xSQL & "     , WK_請求書履歴.前月残高"
            xSQL = xSQL & "     , D_入金前回.入金金額"
            xSQL = xSQL & "     , D_入金前回.値引金額"
            xSQL = xSQL & "     , D_入金前回.振込手数料金額"
            xSQL = xSQL & "     , D_請求書履歴.当月請求金額"
            xSQL = xSQL & "     , D_請求書履歴.当月消費税"
            xSQL = xSQL & "     , D_請求書履歴.入金予定日"
            xSQL = xSQL & "     , D_請求書履歴.備考1"
            xSQL = xSQL & "     , D_請求書履歴.備考2"
            xSQL = xSQL & "     , D_請求書履歴.備考3"
            xSQL = xSQL & "     , M_" & apstrTblNm & "." & apstrTblNm & "名称"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.社名, D_請求.社名)"
            xSQL = xSQL & "     , D_請求書履歴.課金区分"
            xSQL = xSQL & "     , D_請求書履歴.前月請求金額"
            xSQL = xSQL & "     , D_請求書履歴.前月再計算請求金額"
            xSQL = xSQL & "     , D_請求書履歴.前月課金差額"
            xSQL = xSQL & "     , D_請求書履歴.前月課金税差額"
            xSQL = xSQL & "     , D_入金.入金金額"
            xSQL = xSQL & "     , D_入金.値引金額"
            xSQL = xSQL & "     , D_入金.振込手数料金額"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.自動引落区分, D_請求.自動引落区分)"
            xSQL = xSQL & "     , D_請求書履歴.店舗CD"
            xSQL = xSQL & "     , D_請求書履歴.企業CD"
            xSQL = xSQL & "     , D_請求.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.得意先CD, IsNull(D_請求.得意先CD,0))"
            xSQL = xSQL & "     , D_請求書履歴.請求処理日"
            xSQL = xSQL & "     , [D_請求].[請求期間区分]"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率対象合計"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率消費税"
        End If
        If ((apintTenpoCd_From = "" And  apintTenpoCd_To = "") _
            Or (apintTenpoCd_From = "0" And apintTenpoCd_To <> "0")) Then
            '店舗/営業所コードが指定無し もしくは 0～Nで範囲指定された場合のみD_請求、D_請求個別を共に取得する
	        xSQL = xSQL & " UNION "
        End If
		'================■D_請求個別の請求書情報■=================
        If Not (apintTenpoCd_From = "0" And apintTenpoCd_To = "0") Then
            '（店舗/営業所コードが0を指定された場合以外に取得する）
            xSQL = xSQL & "SELECT IsNull(D_請求書履歴.郵便番号, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.郵便番号 ELSE D_請求個別.郵便番号 END) AS 郵便番号"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.住所1, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.住所1    ELSE D_請求個別.住所1    END) AS 住所1"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.住所2, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.住所2    ELSE D_請求個別.住所2    END) AS 住所2"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.部署, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.部署     ELSE D_請求個別.部署     END) AS 部署"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.代表者名, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.代表者名 ELSE IsNull(D_請求個別.代表者名, '') END) AS 代表者名"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.役職, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.役職     ELSE D_請求個別.役職     END) AS 役職"
	        xSQL = xSQL & "     , D_請求書履歴.請求書番号"
	        xSQL = xSQL & "     , D_請求書履歴.締日"
	        xSQL = xSQL & "     , IsNull(WK_請求書履歴.前月残高, 0) - IsNull(D_入金前回.入金金額, 0) - IsNull(D_入金前回.値引金額, 0) - IsNull(D_入金前回.振込手数料金額, 0) AS 前月残高 "
	        xSQL = xSQL & "     , D_請求書履歴.当月請求金額 + D_請求書履歴.当月消費税 AS 当月請求額"
	        xSQL = xSQL & "     , D_請求書履歴.入金予定日"
	        xSQL = xSQL & "     , D_請求書履歴.備考1"
	        xSQL = xSQL & "     , D_請求書履歴.備考2"
	        xSQL = xSQL & "     , D_請求書履歴.備考3,M_" & apstrTblNm & "." & apstrTblNm & "名称 "
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.社名, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.社名 ELSE D_請求個別.社名 END) AS 社名"
	        xSQL = xSQL & "     , D_請求書履歴.課金区分"
	        xSQL = xSQL & "     , D_請求書履歴.前月請求金額"
	        xSQL = xSQL & "     , D_請求書履歴.前月再計算請求金額"
	        xSQL = xSQL & "     , D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 AS 前月課金差額"
	        xSQL = xSQL & "     , IsNull(D_入金.入金金額, 0) 入金金額"
	        xSQL = xSQL & "     , IsNull(D_入金.値引金額, 0) 値引金額"
	        xSQL = xSQL & "     , IsNull(D_入金.振込手数料金額, 0) 振込手数料金額"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.自動引落区分, D_請求個別.自動引落区分) AS 自動引落区分"
	        xSQL = xSQL & "     , D_請求書履歴.店舗CD"
	        xSQL = xSQL & "     , D_請求書履歴.企業CD"
	        xSQL = xSQL & "     , D_請求個別.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ"
	        xSQL = xSQL & "     , IsNull(D_請求書履歴.得意先CD, IsNull(D_請求個別.得意先CD, IsNull(D_請求.得意先CD, 0))) AS 得意先CD"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.請求処理日, '" & Left(apstrSysDate,10) &"') AS 発行日"
            xSQL = xSQL & "     , CASE WHEN [D_請求書履歴].[締日] < CASE [D_請求].[請求期間区分] WHEN 0 THEN '" & xstrBorderDate0 & "' WHEN 1 THEN '" & xstrBorderDate1 & "' WHEN 2 THEN '" & xstrBorderDate2 & "' END"
            xSQL = xSQL & "       THEN 1"
            xSQL = xSQL & "       ELSE 0"
            xSQL = xSQL & "       END AS 前月旧税率フラグ"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率対象合計"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率消費税"
	        xSQL = xSQL & "  FROM D_請求個別"
	        xSQL = xSQL & " INNER JOIN"
	        xSQL = xSQL & "       D_請求"
	        xSQL = xSQL & "    ON D_請求個別.企業区分 = D_請求.企業区分"
	        xSQL = xSQL & "   AND D_請求個別.企業CD = D_請求.企業CD"
	        xSQL = xSQL & "  LEFT JOIN"
	        xSQL = xSQL & "       M_" & apstrTblNm
		    if aglngKigyoKbn = "6" Then 'ﾒｰｶｰ
			    xSQL = xSQL & "   ON D_請求個別.企業CD = M_" & apstrTblNm & ".ASPIT" & apstrTblNm & "CD"
		    Else
			    xSQL = xSQL & "   ON D_請求個別.企業CD = M_" & apstrTblNm & "." & apstrTblNm & "CD"
		    End If
	        xSQL = xSQL & "  LEFT JOIN"
	        xSQL = xSQL & "       (SELECT *"
	        xSQL = xSQL & "          FROM D_請求書履歴 "
	        xSQL = xSQL & "         WHERE D_請求書履歴.企業区分 = " & aglngKigyoKbn
	        xSQL = xSQL & "           AND 締ID = " & aplngSimeID
	        xSQL = xSQL & "           AND 店舗CD <> 0"
	        xSQL = xSQL & "       ) D_請求書履歴"
	        xSQL = xSQL & "    ON D_請求個別.企業区分 = D_請求書履歴.企業区分"
	        xSQL = xSQL & "   AND D_請求個別.企業CD = D_請求書履歴.企業CD"
	        xSQL = xSQL & "   AND D_請求個別.店舗CD = D_請求書履歴.店舗CD"
	        xSQL = xSQL & "  LEFT JOIN "
		    xSQL = xSQL & "       (SELECT D_入金.企業CD"
		    xSQL = xSQL & "             , D_入金.店舗CD"
		    xSQL = xSQL & "             , D_入金.企業区分"
		    xSQL = xSQL & "             , 請求書番号"
		    xSQL = xSQL & "             , SUM(入金金額) AS 入金金額"
		    xSQL = xSQL & "             , SUM(値引金額) AS 値引金額"
		    xSQL = xSQL & "             , SUM(振込手数料金額) AS 振込手数料金額"
	        xSQL = xSQL & "          FROM D_入金 "
	        xSQL = xSQL & "          LEFT JOIN"
	        xSQL = xSQL & "               (SELECT 企業CD"
	        xSQL = xSQL & "                     , 企業区分"
	        xSQL = xSQL & "                     , 店舗CD"
	        xSQL = xSQL & "                     , MAX(締日) 前回締日"
	        xSQL = xSQL & "                  FROM D_請求書履歴"
	        xSQL = xSQL & "                 WHERE D_請求書履歴.企業区分= " & aglngKigyoKbn
	        xSQL = xSQL & "                   AND 締ID < " & aplngSimeID
	        xSQL = xSQL & "                   AND 店舗CD <> 0"
	        xSQL = xSQL & "                 GROUP BY"
	        xSQL = xSQL & "                       企業CD,企業区分,店舗CD"
	        xSQL = xSQL & "               ) WK_前回締"
	        xSQL = xSQL & "            ON D_入金.企業区分 = WK_前回締.企業区分"
	        xSQL = xSQL & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSQL = xSQL & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSQL = xSQL & "         WHERE (   D_入金.入金日付 <= WK_前回締.前回締日"
	        xSQL = xSQL & "                OR D_入金.対象締年月 IS NULL)"
	        xSQL = xSQL & "           AND D_入金.店舗CD <> 0"
	        xSQL = xSQL & "         GROUP BY"
	        xSQL = xSQL & "               D_入金.企業CD, D_入金.店舗CD, D_入金.企業区分, 請求書番号"
	        xSQL = xSQL & "       ) AS D_入金前回"
	        xSQL = xSQL & "    ON D_請求個別.企業CD = D_入金前回.企業CD"
	        xSQL = xSQL & "   AND D_請求個別.企業区分 = D_入金前回.企業区分"
	        xSQL = xSQL & "   AND D_請求個別.店舗CD = D_入金前回.店舗CD"
            xSQL = xSQL & "  LEFT JOIN "
		    xSQL = xSQL & "       (SELECT D_入金.企業CD"
		    xSQL = xSQL & "             , D_入金.店舗CD"
		    xSQL = xSQL & "             , D_入金.企業区分"
		    xSQL = xSQL & "             , 請求書番号"
		    xSQL = xSQL & "             , SUM(入金金額) AS 入金金額"
		    xSQL = xSQL & "             , SUM(値引金額) AS 値引金額"
		    xSQL = xSQL & "             , SUM(振込手数料金額) AS 振込手数料金額"
            xSQL = xSQL & "          FROM D_入金"
	        xSQL = xSQL & "          LEFT JOIN"
	        xSQL = xSQL & "               (SELECT 企業CD"
	        xSQL = xSQL & "                     , 企業区分"
	        xSQL = xSQL & "                     , 店舗CD"
	        xSQL = xSQL & "                     , MAX(締日) 前回締日"
	        xSQL = xSQL & "                  FROM D_請求書履歴"
	        xSQL = xSQL & "                 WHERE D_請求書履歴.企業区分 = " & aglngKigyoKbn
	        xSQL = xSQL & "                   AND 締ID < " & aplngSimeID
	        xSQL = xSQL & "                   AND 店舗CD <> 0"
	        xSQL = xSQL & "                 GROUP BY"
	        xSQL = xSQL & "                       企業CD,企業区分,店舗CD"
	        xSQL = xSQL & "               ) WK_前回締"
	        xSQL = xSQL & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	        xSQL = xSQL & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSQL = xSQL & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSQL = xSQL & "         WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
            xSQL = xSQL & "         GROUP BY"
            xSQL = xSQL & "               D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号"
            xSQL = xSQL & "       ) AS D_入金"
            xSQL = xSQL & "    ON D_請求個別.企業CD = D_入金.企業CD"
            xSQL = xSQL & "   AND D_請求個別.企業区分 = D_入金.企業区分"
            xSQL = xSQL & "   AND D_請求個別.店舗CD = D_入金.店舗CD"
	        xSQL = xSQL & "  LEFT JOIN"
	        xSQL = xSQL & "       (SELECT D_請求書履歴.企業区分"
	        xSQL = xSQL & "             , D_請求書履歴.企業CD"
	        xSQL = xSQL & "             , D_請求書履歴.店舗CD"
	        xSQL = xSQL & "             ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                        D_請求書履歴.計算列_標準税率対象合計 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.当月請求金額 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                        D_請求書履歴.計算列_標準税率消費税 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.当月消費税 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                    0 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.前月課金差額 "
	        xSQL = xSQL & "                    End ) "
	        xSQL = xSQL & "                    + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSQL = xSQL & "                    0 "
	        xSQL = xSQL & "                    ELSE "
	        xSQL = xSQL & "                        D_請求書履歴.前月課金税差額 "
	        xSQL = xSQL & "                    End )) AS 前月残高 "
	        xSQL = xSQL & "          FROM D_請求書履歴"
	        xSQL = xSQL & "         WHERE D_請求書履歴.締日<'" & apstrSeiYMD & "'"
	        xSQL = xSQL & "           AND 店舗CD <> 0"
	        xSQL = xSQL & "         GROUP BY"
	        xSQL = xSQL & "               D_請求書履歴.企業区分, D_請求書履歴.企業CD, D_請求書履歴.店舗CD"
	        xSQL = xSQL & "       ) AS WK_請求書履歴 "
	        xSQL = xSQL & "    ON D_請求個別.企業区分 = WK_請求書履歴.企業区分"
	        xSQL = xSQL & "   AND D_請求個別.企業CD = WK_請求書履歴.企業CD"
	        xSQL = xSQL & "   AND D_請求個別.店舗CD = WK_請求書履歴.店舗CD"
            If apintHakkoKbn="0" And apintDifferenceOfDepositFlg = "1" Then
                '入金差異ありのみ
                '【入金合計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "    SELECT"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "      , SUM(D_入金.入金金額) AS 入金合計金額 "
                xSql = xSql & "    FROM"
                xSql = xSql & "      D_入金 "
                xSql = xSql & "    WHERE"
                xSql = xSql & "      D_入金.入金日付 <= '" & xstrDepositYMD & "' "
                xSql = xSql & "    GROUP BY"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "  ) AS D_入金_入金合計 "
                xSql = xSql & "    ON D_請求個別.企業区分 = D_入金_入金合計.企業区分 "
                xSql = xSql & "    AND D_請求個別.企業CD = D_入金_入金合計.企業CD "
                xSql = xSql & "    AND D_請求個別.店舗CD = D_入金_入金合計.店舗CD "
                '【請求累計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "  	SELECT "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "      ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月請求金額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率消費税 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月消費税 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金差額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金税差額 "
                xSql = xSql & "       End )) AS 請求累計金額 "
                xSql = xSql & "	  FROM D_請求書履歴"
                xSql = xSql & "	  LEFT JOIN D_請求"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴.企業区分"
                xSql = xSql & "	  AND  D_請求.企業CD = D_請求書履歴.企業CD"
                'D_請求.請求予定月(0:翌月/1:翌々月/2:翌々々月)の設定から、検索実行時の請求累計金額の累計期間（To）を求める
                xSql = xSql & "	  WHERE D_請求書履歴.締日 <= LEFT(CONVERT(VARCHAR,DATEADD(month, (D_請求.請求予定月+1)*-1,'" & xstrDepositYMD & "'),111),7) + '/99'"
                xSql = xSql & "	  GROUP BY "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "	     , D_請求.請求予定月"
                xSql = xSql & "	  ) AS D_請求書履歴_請求累計"
                xSql = xSql & "	  ON D_請求個別.企業区分 = D_請求書履歴_請求累計.企業区分 "
                xSql = xSql & "   AND D_請求個別.企業CD = D_請求書履歴_請求累計.企業CD  "
                xSql = xSql & "   AND D_請求個別.店舗CD = D_請求書履歴_請求累計.店舗CD  "
            End If
	        xSQL = xSQL & " WHERE D_請求書履歴.企業区分= " & aglngKigyoKbn
	        xSQL = xSQL & "   AND 締ID = " & aplngSimeID
	        xSQL = xSQL & "   AND 請求書発行区分=1"
		    If (apintHakkoKbn = "0") Then
			    '発行
			    xSQL = xSQL & " AND D_請求書履歴.発行ﾌﾗｸﾞ=0 "
                'コード
                If aglngKigyoCdF <>"" And aglngKigyoCdT <>"" Then
				    xSQL = xSQL & " AND D_請求書履歴.企業CD BETWEEN " & aglngKigyoCdF & " AND " & aglngKigyoCdT
			    End If
                '店舗/営業所コード
                If apintTenpoCd_From <> "" And apintTenpoCd_To <> "" Then
                    xSql=xSql & " AND   D_請求書履歴.店舗CD BETWEEN " & apintTenpoCd_From & " AND " & apintTenpoCd_To
                End If
			    '請求書番号
			    If aglngSeiNoF <>"" And aglngSeiNoT <>"" Then
				    xSQL = xSQL & " AND CONVERT(numeric,D_請求書履歴.請求書番号) BETWEEN " & aglngSeiNoF & " AND " & aglngSeiNoT
			    End If
			    '名称
			    If agstrKigyoNM <>"" Then
				    If aglngKigyoKbn = "3" Then
					    xSQL = xSQL & " AND   企業略称 LIKE '%" & agstrKigyoNM & "%' "
				    ElseIf aglngKigyoKbn = "2" Then
					    xSQL = xSQL & " AND   仕入先略称 LIKE '%" & agstrKigyoNM & "%' "
				    Else
					    xSQL = xSQL & " AND   ﾒｰｶｰ略称 LIKE '%" & agstrKigyoNM & "%' "
				    End If
			    End If
			    'ZEROを含まない
			    'Rev 11.4.4 edit
			    'If agintZeroFlg = "0" Then
			    If agintZeroFlg = "0" AND apintZeroNomiFlg = "0" Then
			        xSQL = xSQL & " AND ( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSQL = xSQL & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			        xSQL = xSQL & "       - (IsNull(D_入金.入金金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.値引金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.振込手数料金額,0))"
			        xSQL = xSQL & "       + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSQL = xSQL & "      ELSE "
			        xSQL = xSQL & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			        xSQL = xSQL & "       - (IsNull(D_入金.入金金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.値引金額,0) +"
			        xSQL = xSQL & "         IsNull(D_入金.振込手数料金額,0))"
			        xSQL = xSQL & "       + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			        xSQL = xSQL & "       + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			        xSQL = xSQL & "   End ) <> 0"
			    End If
			    'Rev 11.4.4 add
			    'ZEROのみ
			    If apintZeroNomiFlg = "1" Then
			        xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSql=xSql & "          IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
				    xSql=xSql & "        - (IsNull(D_入金.入金金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.値引金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.振込手数料金額,0))"
			        xSql=xSql & "        + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSql=xSql & " ELSE "
			        xSql=xSql & "          IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
				    xSql=xSql & "        - (IsNull(D_入金.入金金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.値引金額,0) +"
				    xSql=xSql & "          IsNull(D_入金.振込手数料金額,0))"
			        xSql=xSql & "        + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
			        xSql=xSql & "        + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			        xSql=xSql & " End ) = 0"
			        xSql=xSql & " AND CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			        xSql=xSql & "          D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			        xSql=xSql & " ELSE "
			        xSql=xSql & "         (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			        xSql=xSql & " End = 0)"
			    End If
			    'WEB発行含む
			    If agintWebFukumuFlg = "0" And agintWebNomiFlg = "0" Then
			    'Rev 11.5.30 請求個別も加味するよう修正 by doi
				    'xSQL = xSQL & " AND   D_請求.WEB発行 = 0 "
				    xSQL = xSQL & " AND	D_請求個別.WEB発行 = 0 "
			    End If
			    'WEB発行のみ
			    If agintWebNomiFlg = "1" Then
			    'Rev 11.5.30 請求個別も加味するよう修正 by doi
				    'xSQL = xSQL & " AND   D_請求.WEB発行 = 1 "
				    xSQL = xSQL & " AND	D_請求個別.WEB発行 = 1 "
			    End If
                '期間内に請求マスタ変更ありのみ(企業区分=6(メーカー)の場合、D_請求個別は設定できないので取得しない)
                If apintCahngeMstFlg = "1" AND aglngKigyoKbn <> 6 Then
                    xSql=xSql & " AND ("
                    xSql=xSql & "   EXISTS ("
                    '--L_請求マスタ変更日の情報
                    xSql=xSql & "       SELECT *"
                    xSql=xSql & "       FROM L_請求マスタ変更日"
                    xSql=xSql & "       WHERE L_請求マスタ変更日.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND L_請求マスタ変更日.企業CD = D_請求個別.企業CD"
                    xSql=xSql & "       AND L_請求マスタ変更日.店舗CD = D_請求個別.店舗CD"
                    xSql=xSql & "       AND L_請求マスタ変更日.変更日付 BETWEEN '" & apstrMstChangeKikan_From & "' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "   )"
                    xSql=xSql & "   OR EXISTS ("
                    '--D_請求の契約開始日等の変更分（※請求集計店舗の設定あり）
                    xSql=xSql & "       SELECT *"
                    xSql=xSql & "       FROM D_請求 AS TEMP_請求_変更分"
                    xSql=xSql & "       WHERE TEMP_請求_変更分.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND TEMP_請求_変更分.上位企業CD = D_請求個別.企業CD"
                    xSql=xSql & "       AND TEMP_請求_変更分.上位店舗CD = D_請求個別.店舗CD"
                    xSql=xSql & "       AND ("
                    xSql=xSql & "        TEMP_請求_変更分.契約開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "        OR TEMP_請求_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "       )" 
                    xSql=xSql & "   ) "     
                    xSql=xSql & "   OR EXISTS ("
                    '--D_請求個別の新課金開始日変更分（個別発行なし分　※請求集計店舗の設定あり）
                    xSql=xSql & "       SELECT *"
                    xSql=xSql & "       FROM D_請求個別 AS TEMP_請求個別_変更分"
                    xSql=xSql & "       WHERE TEMP_請求個別_変更分.企業区分 = " & aglngKigyoKbn
                    xSql=xSql & "       AND TEMP_請求個別_変更分.上位企業CD = D_請求個別.企業CD"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.上位店舗CD = D_請求個別.店舗CD"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.請求書発行区分 = 0"
                    xSql=xSql & "       AND TEMP_請求個別_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                    xSql=xSql & "   ) "              
                    xSql=xSql & "   OR "
                    '--D_請求個別の新課金開始日変更分（個別発行分）
                    xSql=xSql & "       D_請求個別.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"              
                    xSql=xSql & ")"
                End If
                '入金差異ありのみ
                If apintDifferenceOfDepositFlg = "1" Then
                    xSql=xSql & "       AND IsNull(D_入金_入金合計.入金合計金額,0) <> IsNull(D_請求書履歴_請求累計.請求累計金額,0) "
                End If
                '自動引落分のみ
                If apintAutomaticWithdrawalFlg = "1" And apintBankTransferFlg = "0" Then
                    xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求個別.自動引落区分) = 1"
                End If
                '振込のみ
                If apintAutomaticWithdrawalFlg = "0" And apintBankTransferFlg = "1" Then
                    xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求個別.自動引落区分) = 0"
                End If
			    '優先順位
			    If agintYusenzyuni <> "3" Then
			    'Rev 11.5.30 請求個別も加味するよう修正 by doi
				    'xSQL = xSQL & " AND   D_請求.優先順位 = " & agintYusenzyuni & " "
				    xSQL = xSQL & " AND   D_請求個別.優先順位 = " & agintYusenzyuni & " "
			    End If
		    Else
			    '再発行
		        xSQL = xSQL & " AND CONVERT(numeric,D_請求書履歴.請求書番号) IN (" & apstrSeiNo & ")"
		    End If
            xSQL = xSQL & " GROUP BY"
            xSQL = xSQL & "       IsNull(D_請求書履歴.郵便番号, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.郵便番号 ELSE D_請求個別.郵便番号 END)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.住所1, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.住所1    ELSE D_請求個別.住所1    END)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.住所2, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.住所2    ELSE D_請求個別.住所2    END)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.部署, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.部署     ELSE D_請求個別.部署     END)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.代表者名, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.代表者名 ELSE IsNull(D_請求個別.代表者名, '') END)"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.役職, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.役職     ELSE D_請求個別.役職     END)"
            xSQL = xSQL & "     , D_請求書履歴.請求書番号"
            xSQL = xSQL & "     , D_請求書履歴.締日"
            xSQL = xSQL & "     , WK_請求書履歴.前月残高"
            xSQL = xSQL & "     , D_入金前回.入金金額"
            xSQL = xSQL & "     , D_入金前回.値引金額"
            xSQL = xSQL & "     , D_入金前回.振込手数料金額"
            xSQL = xSQL & "     , D_請求書履歴.当月請求金額"
            xSQL = xSQL & "     , D_請求書履歴.当月消費税"
            xSQL = xSQL & "     , D_請求書履歴.入金予定日"
            xSQL = xSQL & "     , D_請求書履歴.備考1"
            xSQL = xSQL & "     , D_請求書履歴.備考2"
            xSQL = xSQL & "     , D_請求書履歴.備考3"
            xSQL = xSQL & "     , M_" & apstrTblNm & "." & apstrTblNm & "名称"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.社名, CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.社名 ELSE D_請求個別.社名 END)"
            xSQL = xSQL & "     , D_請求書履歴.課金区分 "
            xSQL = xSQL & "     , D_請求書履歴.前月請求金額"
            xSQL = xSQL & "     , D_請求書履歴.前月再計算請求金額"
            xSQL = xSQL & "     , D_請求書履歴.前月課金差額"
            xSQL = xSQL & "     , D_請求書履歴.前月課金税差額"
            xSQL = xSQL & "     , D_入金.入金金額"
            xSQL = xSQL & "     , D_入金.値引金額"
            xSQL = xSQL & "     , D_入金.振込手数料金額"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.自動引落区分, D_請求個別.自動引落区分)"
            xSQL = xSQL & "     , D_請求書履歴.店舗CD"
            xSQL = xSQL & "     , D_請求書履歴.企業CD"
            xSQL = xSQL & "     , D_請求個別.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ"
            xSQL = xSQL & "     , IsNull(D_請求書履歴.得意先CD, IsNull(D_請求個別.得意先CD, IsNull(D_請求.得意先CD, 0)))"
            xSQL = xSQL & "     , D_請求書履歴.請求処理日"
            xSQL = xSQL & "     , [D_請求].[請求期間区分]"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率対象合計"
            xSQL = xSQL & "     , D_請求書履歴.計算列_標準税率消費税"
	    End If    
        xSQL = xSQL & " ORDER BY 7"
        Call csWriteDebugLog("afCreateWk-4(crw.asp)", "【SQL】" & xSQL)
        
		'検索データの取得
		Select Case cfMkArraySearchData(xSQL, agintSeikyusyoCnt, agvalSeikyusyoData, False)
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'何もしない
			Case SQL_NG
			    apintErrCd = 99
				Call asDisplayMsg
				Call csOutputLogTxt(err.number, "afCreateWk-4(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
			    Exit Function
			Case Else
                lngKensuuT = 0

				'▽▽▽▽▽▽▽▽▽▽▽▽ 請求情報別ループ処理 ▽▽▽▽▽▽▽▽▽▽▽▽
				For i = 0 To UBound(agvalSeikyusyoData,2)
					
					        
				'レイアウト新旧判断
                If apintLayoutFormatType = -1 Then
                    If CStr(agvalSeikyusyoData(7, i)) >= apstrInvoiceStartDate Then
                        apintLayoutFormatType = 2
                    Else
                        If CStr(agvalSeikyusyoData(7, i)) >= apstrReducedTaxRateStartDate Then
                            apintLayoutFormatType = 1
                        Else
                            apintLayoutFormatType = 0
                        End If
                    End If
                Else                           
                    If ((CStr(agvalSeikyusyoData(7, i)) >= apstrReducedTaxRateStartDate And apintLayoutFormatType = 0)  Or _
                        (CStr(agvalSeikyusyoData(7, i)) <  apstrReducedTaxRateStartDate And apintLayoutFormatType = 1)) Or _
                       ((CStr(agvalSeikyusyoData(7, i)) >= apstrInvoiceStartDate        And apintLayoutFormatType = 0)  Or _
                        (CStr(agvalSeikyusyoData(7, i)) <  apstrInvoiceStartDate         And apintLayoutFormatType = 2)) Then
                        '新旧フォーマット混在エラー
                        If apintLayoutFormatType = 2 Then
                            apintErrCd = 21
                        Else
                            apintErrCd = 20
                        End If
                        Call csOutputLogTxt(err.number, "afCreateWk-3(crw.asp):新旧フォーマット混在エラー【SQL】" & xSQL, "Error","gdr060")
                        Call asDisplayMsg
                        Exit Function
                    End If
                End If
                    
					
                    Dim xZenSaikeisan
                    Dim xDiffTukaMoney
                    Dim xTempSql
                    If Left(apstrSeiYMD, 7) >= "2009/06" Then
                        '新バージョン
                        
                        '前月再計算の請求差額計を取得しておく
                        xTempSql = "SELECT 元請求金額 FROM D_請求書履歴明細 WHERE 請求書番号 = '" & agvalSeikyusyoData(6, i) & "' AND 明細名称 = '請求差額計'"
                        Call csWriteDebugLog("afCreateWk-6(crw.asp)", "【SQL】" & xTempSql)
                        If cfGetSearchData(xTempSql, xZenSaikeisan, False) = SQL_SUCCESS Then
                            xZenSaikeisan = CLng(xZenSaikeisan)
                        Else
                            apintErrCd = 99
                            Call asDisplayMsg
                            Call csOutputLogTxt(err.number, "afCreateWk-6(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
                            Exit Function
                        End If
                        
                        If xZenSaikeisan = 0 Then
                            '前月請求差額が0の場合、前月通過差額の存在チェック
                            xTempSql = "SELECT ISNULL(SUM(明細金額), 0) FROM D_請求書履歴明細 WHERE 請求書番号 = '" & agvalSeikyusyoData(6, i) & "' AND 前月ﾌﾗｸﾞ = 1 AND 課金区分 = 2 AND 明細金額 Is Not Null"
                            Call csWriteDebugLog("afCreateWk-7(crw.asp)", "【SQL】" & xTempSql)
                            If cfGetSearchData(xTempSql, xDiffTukaMoney, False) = SQL_SUCCESS Then
                                xDiffTukaMoney = CLng(xDiffTukaMoney)
                            Else
                                apintErrCd = 99
                                Call asDisplayMsg
                                Call csOutputLogTxt(err.number, "afCreateWk-7(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
                                Exit Function
                            End If
                        End If
                        
                        xWHERE = ""
                        xWHERE = xWHERE & " WHERE D_請求書履歴明細.明細ﾌﾗｸﾞ <> 9"
                        xWHERE = xWHERE & "   AND "
                        xWHERE = xWHERE & " ("
                        '                          ▽▽▽ 当月明細 ▽▽▽
                        xWHERE = xWHERE & "     (    D_請求書履歴明細.明細名称 <> ''"
                        xWHERE = xWHERE & "      AND D_請求書履歴明細.行番号 < 9974"
                        xWHERE = xWHERE & "      AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 0"
                        xWHERE = xWHERE & "      AND ( (D_請求書履歴明細.課金区分 NOT IN (0, 9) AND IsNull(D_請求書履歴明細.元請求金額, 0) <> 0) OR D_請求書履歴明細.課金区分 IN (0, 9) )"
                        xWHERE = xWHERE & "     )"
                        '
                        xWHERE = xWHERE & "     OR "
                        '                          ▼▼▼ 前月明細 ▼▼▼
                        xWHERE = xWHERE & "     (    D_請求書履歴明細.明細名称 <> ''"
                        xWHERE = xWHERE & "      AND D_請求書履歴明細.行番号 < 9974"
                        xWHERE = xWHERE & "      AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 1"
                        If xZenSaikeisan = 0 Then
                            If xDiffTukaMoney = 0 Then
                                '前月通過差額0の場合
                                ' ⇒ 前月明細は出力しない
                                xWHERE = xWHERE & "      AND (D_請求書履歴明細.企業CD = 0 OR D_請求書履歴明細.明細金額 Is Not Null)"
                                xWHERE = xWHERE & "      AND (D_請求書履歴明細.明細名称 <> '請求差額計' OR D_請求書履歴明細.元請求金額 <> 0)"
                                xWHERE = xWHERE & "      AND D_請求書履歴明細.明細金額 Is Not Null"
                                xWHERE = xWHERE & "      AND D_請求書履歴明細.請求金額 Is Not Null"
                                xWHERE = xWHERE & "      AND D_請求書履歴明細.明細名称 <> '前月再集計額'"
                            Else
                                '前月通過差額が存在する場合(Rev11.3.10追加ロジック)
                                ' ⇒ 再集計ヘッダ、差額明細、差額計、空白行を表示
                                xWHERE = xWHERE & "      AND ( D_請求書履歴明細.明細名称 = '前月再集計額' OR D_請求書履歴明細.明細名称 = '請求差額計' OR  (D_請求書履歴明細.課金区分 = 2 AND D_請求書履歴明細.明細金額 Is Not Null) )"
                                xWHERE = xWHERE & "      OR ( 明細名称 = '' AND 明細金額 Is Null)"
                            End If
                            
                        Else
                            '前月請求差額が存在する場合
                            ' ⇒ 前月明細、空白行を表示
                            xWHERE = xWHERE & "      OR (明細名称 = '' AND 明細金額 Is Null)"
                        End If
                        xWHERE = xWHERE & "     )"
                        xWHERE = xWHERE & "     OR "
                        '                          ▽▽▽ 当月消費税 ▽▽▽
                        If apintLayoutFormatType = 1 Or apintLayoutFormatType = 2 Then
                            '新フォーマットでは・・・・
                            '9999 ：’旧税率対象合計’or ’10%対象合計’
                            '10000：’旧税率消費税’  or ’10%消費税’
                            '10001：’消費税’※出力しない
                            xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 BETWEEN 9999 AND 10000 AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 0)"
                        Else
                            '旧フォーマットでは・・・・
                            '9999：’消費税’
                            xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 = 9999 AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 0)"
                        End If
                        '適格請求書対応フォーマットでは前月消費税を表示しない
                        If apintLayoutFormatType <> 2 Then
                            xWHERE = xWHERE & "     OR "
                            '                      ▼▼▼ 前月消費税 ▼▼▼
                            If apintLayoutFormatType = 1 Then
                                '軽減税率対応フォーマットでは・・・・
                                '9999 ：’旧税率対象合計’or ’10%対象合計’
                                '10000：’旧税率消費税’  or ’10%消費税’
                                '10001：’消費税’※出力しない
                                xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 BETWEEN 9999 AND 10000 AND D_請求書履歴.前月課金差額 <> 0 AND D_請求書履歴.前月課金税差額 <> 0 AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 1)"
                            Else
                                '旧フォーマットでは・・・・
                                '9999：’消費税’
                                xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 = 9999 AND D_請求書履歴.前月課金差額 <> 0 AND D_請求書履歴.前月課金税差額 <> 0 AND D_請求書履歴明細.前月ﾌﾗｸﾞ = 1)"
                            End If
                        End If
                        If agvalSeikyusyoData(26, i) = "1" then
                            xWHERE = xWHERE & "     OR "
                            '                      ▽▽▽ システム明細 ▽▽▽
                            xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 >= 9974 AND D_請求書履歴明細.行番号 <= 9983 AND D_請求書履歴明細.明細名称 <> '')"
                            
                        End If
                        xWHERE = xWHERE & "     OR "
                        '                          ▽▽▽ その他明細 ▽▽▽
                        xWHERE = xWHERE & "     (D_請求書履歴明細.行番号 >= 9985 AND D_請求書履歴明細.行番号 <= 9998 AND D_請求書履歴明細.明細名称 <> '' AND D_請求書履歴明細.請求金額 <> 0)"
                        xWHERE = xWHERE & " )"
                    Else
                        '旧バージョン対応
                        xWHERE = ""
                        'ｼｽﾃﾑ明細出力ﾌﾗｸﾞがONの場合のみ、ｼｽﾃﾑ明細を出力する
                        xWHERE = xWHERE & " WHERE"
                        xWHERE = xWHERE & " ("
                        if agvalSeikyusyoData(26, i) = "1" then
                            xWHERE = xWHERE & "(行番号 BETWEEN 9974 AND 9983 AND 明細名称 <> '') "
                        else
                            xWHERE = xWHERE & "(行番号 NOT BETWEEN 9974 AND 9983 AND 明細名称 <> '' AND 請求金額 <> 0) "
                        end if
                        xWHERE = xWHERE & " OR (行番号 BETWEEN 9984 AND 9998 AND 請求金額 <> 0) "
                        xWHERE = xWHERE & " OR (行番号<9974 AND D_請求書履歴.前月課金差額<>0 AND 前月ﾌﾗｸﾞ=1) "
                        xWHERE = xWHERE & " OR (行番号<9974 AND 前月ﾌﾗｸﾞ=0) "
                        xWHERE = xWHERE & " OR (行番号=9999 AND 前月ﾌﾗｸﾞ=0) "
                        xWHERE = xWHERE & " OR (行番号=9999 AND D_請求書履歴.前月課金差額<>0 AND D_請求書履歴.前月課金税差額<>0 AND 前月ﾌﾗｸﾞ=1)"
                        xWHERE = xWHERE & " ) "
                        xWHERE = xWHERE & " AND   (明細ﾌﾗｸﾞ <> 9) "
                        xWHERE = xWHERE & " AND "
                        xWHERE = xWHERE & " ("
                        xWHERE = xWHERE & "    ((請求金額 IS NOT NULL) OR (単価料率 IS NOT NULL AND 単価料率 <> 0)) "
                        xWHERE = xWHERE & " OR (請求金額 IS NULL AND 単価料率 IS NULL AND ISNULL(明細名称,'')<>'')"
                        xWHERE = xWHERE & " OR 前月ﾌﾗｸﾞ = 1"
                        xWHERE = xWHERE & " ) "
                    End If
					
					lngKensuu = 0
					apstrValue = 0
					
					'表示明細数の取得
					xSQL = ""
					xSQL = xSQL & "SELECT COUNT(D_請求書履歴明細.請求書番号)"
					xSQL = xSQL & "  FROM (SELECT *"
					xSQL = xSQL & "          FROM D_請求書履歴明細"
					xSQL = xSQL & "         WHERE 請求書番号 = '" & agvalSeikyusyoData(6, i) & "'"
			        xSQL = xSQL & "       ) AS D_請求書履歴明細 "
			        xSQL = xSQL & "  LEFT JOIN"
			        xSQL = xSQL & "       (SELECT *"
			        xSQL = xSQL & "          FROM D_請求書履歴"
					xSQL = xSQL & "         WHERE 請求書番号 = '" & agvalSeikyusyoData(6, i) & "'"
			        xSQL = xSQL & "       ) AS D_請求書履歴 "
			        xSQL = xSQL & "    ON D_請求書履歴明細.請求書番号 = D_請求書履歴.請求書番号 "
					xSQL = xSQL & xWHERE
                    Call csWriteDebugLog("afCreateWk-8(crw.asp)", "【SQL】" & xSQL)
                    
					'SQL実行
					Select Case (cfGetSearchData(xSQL, apstrValue, False))
						Case SQL_NG
							apintErrCd = 99
							Call asDisplayMsg
							Call csOutputLogTxt(err.number, "afCreateWk-8(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
							Exit Function
						Case SQL_DATA_NONE
							apintErrCd = 1
							Call asDisplayMsg
							Exit Function
					End Select
                    
                    '請求ｺﾝﾄﾛｰﾙマスタのデータ取得
                    '(D_請求書履歴.締日に対応するデータを取得する)
	                If Not afGetSeiCtrlMstData(agvalSeikyusyoData(6, i), xvalSeiCtrlData) Then
		                Call asDisplayMsg()
		                Exit Function
	                End If
	                Select Case apintLayoutFormatType
                    Case 2
                        xSQL = "INSERT INTO [SVD_請求書t] "
                    Case 1
                        xSQL = "INSERT INTO [SVD_請求書k] "
                    Case Else
                        xSQL = "INSERT INTO SVD_請求書 "
                    End Select
                    xSQL = xSQL & "(SESSIONID"
                    xSQL = xSQL & ",作成日時"
                    xSQL = xSQL & ",請求書番号"
                    xSQL = xSQL & ",締ID"
                    xSQL = xSQL & ",企業区分"
                    xSQL = xSQL & ",企業CD"
                    xSQL = xSQL & ",店舗CD"
                    xSQL = xSQL & ",郵便番号"
                    xSQL = xSQL & ",住所1"
                    xSQL = xSQL & ",住所2"
                    xSQL = xSQL & ",部署"
                    xSQL = xSQL & ",代表者名"
                    xSQL = xSQL & ",役職"
                    xSQL = xSQL & ",締日"
                    xSQL = xSQL & ",問合せ1"
                    xSQL = xSQL & ",問合せ2"
                    xSQL = xSQL & ",問合せ3"
                    xSQL = xSQL & ",問合せ4"
                    xSQL = xSQL & ",問合せ5"
                    xSQL = xSQL & ",問合せ6"
                    xSQL = xSQL & ",口座情報1"
                    xSQL = xSQL & ",口座情報2"
                    xSQL = xSQL & ",口座情報3"
                    xSQL = xSQL & ",口座情報4"
                    xSQL = xSQL & ",前月残高"
                    xSQL = xSQL & ",当月請求額"
                    xSQL = xSQL & ",入金予定日"
                    xSQL = xSQL & ",備考1"
                    xSQL = xSQL & ",備考2"
                    xSQL = xSQL & ",備考3"
                    xSQL = xSQL & ",名称"
                    xSQL = xSQL & ",社名"
                    xSQL = xSQL & ",前月請求金額"
                    xSQL = xSQL & ",前月再計算請求金額"
                    xSQL = xSQL & ",前月課金差額"
                    xSQL = xSQL & ",入金金額"
                    xSQL = xSQL & ",値引金額"
                    xSQL = xSQL & ",振込手数料金額"
                    xSQL = xSQL & ",自動引落区分"
                    xSQL = xSQL & ",得意先CD"
                    xSQL = xSQL & ",明細名称"
                    xSQL = xSQL & ",請求期間自"
                    xSQL = xSQL & ",請求期間至"
                    If apintLayoutFormatType = 1 Then
                        xSQL = xSQL & ",旧税率識別"
                    End If
                    xSQL = xSQL & ",明細金額"
                    xSQL = xSQL & ",請求金額"
                    xSQL = xSQL & ",単価料率"
                    xSQL = xSQL & ",履歴課金区分"
                    xSQL = xSQL & ",明細課金区分"
                    xSQL = xSQL & ",調整ﾌﾗｸﾞ"
                    xSQL = xSQL & ",行番号"
                    xSQL = xSQL & ",明細ﾌﾗｸﾞ"
                    xSQL = xSQL & ",表示明細数"
                    xSQL = xSQL & ",ﾍﾟｰｼﾞ番号"
                    xSQL = xSQL & ",前月ﾌﾗｸﾞ"
                    xSQL = xSQL & ",個別明細"
                    xSQL = xSQL & ",発行日"
                    If apintLayoutFormatType = 2 Then
                        xSQL = xSQL & ",登録番号"
                        xSQL = xSQL & ",[10%対象合計]"
                        xSQL = xSQL & ",[10%消費税]"
                    End If
                    xSQL = xSQL & ") "
                    xSQL = xSQL & "SELECT"
                    xSQL = xSQL & " '" & apstrSessionID & "' AS SESSIONID"
                    xSQL = xSQL & ",'" & apstrSysDate & "' AS 作成日時"
                    xSQL = xSQL & ",D_請求書履歴明細.請求書番号 "
                    xSQL = xSQL & "," & aplngSimeID & " AS 締ID"
                    xSQL = xSQL & "," & aglngKigyoKbn & " AS 企業区分"
                    xSQL = xSQL & "," & agvalSeikyusyoData(25, i) & " AS 企業CD"
                    xSQL = xSQL & "," & agvalSeikyusyoData(24, i) & " AS 店舗CD"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(0, i) & "' AS 郵便番号"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(1, i) & "' AS 住所1"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(2, i) & "' AS 住所2"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(3, i) & "' AS 部署"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(4, i) & "' AS 代表者名"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(5, i) & "' AS 役職"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(7, i) & "' AS 締日"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(0, 0) & "' AS 問合せ1"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(1, 0) & "' AS 問合せ2"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(2, 0) & "' AS 問合せ3"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(3, 0) & "' AS 問合せ4"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(4, 0) & "' AS 問合せ5"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(5, 0) & "' AS 問合せ6"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(6, 0) & "' AS 口座情報1"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(7, 0) & "' AS 口座情報2"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(8, 0) & "' AS 口座情報3"
                    xSQL = xSQL & ",'" & xvalSeiCtrlData(9, 0) & "' AS 口座情報4"
                    xSQL = xSQL & "," & agvalSeikyusyoData(8, i) & " AS 前月残高"
                    xSQL = xSQL & "," & agvalSeikyusyoData(9, i) & " AS 当月請求額"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(10, i) & "' AS 入金予定日"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(11, i) & "' AS 備考1"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(12, i) & "' AS 備考2"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(13, i) & "' AS 備考3"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(14, i) & "' AS 名称"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(15, i) & "' AS 社名"
                    xSQL = xSQL & "," & agvalSeikyusyoData(17, i) & " AS 前月請求金額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(18, i) & " AS 前月再計算請求金額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(19, i) & " AS 前月課金差額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(20, i) & " AS 入金金額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(21, i) & " AS 値引金額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(22, i) & " AS 振込手数料金額"
                    xSQL = xSQL & "," & agvalSeikyusyoData(23, i) & " AS 自動引落区分"
                    xSQL = xSQL & "," & agvalSeikyusyoData(27, i) & " AS 得意先CD"
                    xSQL = xSQL & ",D_請求書履歴明細.明細名称"
                    xSQL = xSQL & ",D_請求書履歴明細.請求期間自"
                    xSQL = xSQL & ",D_請求書履歴明細.請求期間至"
                    If apintLayoutFormatType = 1 Then
                        xSQL = xSQL & ",CASE"
                        xSQL = xSQL & " WHEN [D_請求書履歴明細].[請求金額] IS NULL"
                        xSQL = xSQL & " THEN ''"
                        xSQL = xSQL & " ELSE"
                        xSQL = xSQL & " CASE"
                        xSQL = xSQL & " WHEN [D_請求書履歴明細].[明細ﾌﾗｸﾞ] = 0 AND [D_請求書履歴明細].[請求期間至] > '' AND [D_請求書履歴明細].[請求期間至] < '" & apstrReducedTaxRateStartDate & "'"
                        xSQL = xSQL & " THEN '(旧税率)'"    '課金の明細情報は、[請求期間至]＜軽減税率開始日ならば'(旧税率)'表示
                        If CInt(agvalSeikyusyoData(29, i)) = 1 Then
                            xSQL = xSQL & " WHEN [D_請求書履歴明細].[行番号] BETWEEN 9987 AND 9996 AND [D_請求書履歴明細].[前月ﾌﾗｸﾞ] = 1"
                            xSQL = xSQL & " THEN '(旧税率)'"    '調整項目名1～10は、[前月ﾌﾗｸﾞ]＝1かつ、前月旧税率フラグ＝１ならば'(旧税率)'表示
                            xSQL = xSQL & " WHEN [D_請求書履歴明細].[行番号] < 9972 AND [D_請求書履歴明細].[明細名称] = '請求差額計' AND [D_請求書履歴明細].[前月ﾌﾗｸﾞ] = 1"
                            xSQL = xSQL & " THEN '(旧税率)'"    '請求差額計は、前月旧税率フラグ＝１ならば'(旧税率)'表示
                        End If
                        xSQL = xSQL & " ELSE ''"
                        xSQL = xSQL & " END"
                        xSQL = xSQL & " END AS 旧税率識別"
                    End If
                    xSQL = xSQL & ",D_請求書履歴明細.明細金額"
                    If apintLayoutFormatType = 2 Then
                        xSQL = xSQL & ",CASE D_請求書履歴明細.行番号"
                        xSQL = xSQL & " WHEN 9999 "
                        xSQL = xSQL & " THEN " & agvalSeikyusyoData(30, i) & ""
                        xSQL = xSQL & " WHEN 10000 "
                        xSQL = xSQL & " THEN " & agvalSeikyusyoData(31, i) & ""
                        xSQL = xSQL & " ELSE D_請求書履歴明細.請求金額 END AS 請求金額 "
                    Else
                        xSQL = xSQL & " ,D_請求書履歴明細.請求金額 "
                    End If
                    xSQL = xSQL & ",D_請求書履歴明細.単価料率"
                    xSQL = xSQL & ",D_請求書履歴.課金区分 AS 履歴課金区分"
                    xSQL = xSQL & ",D_請求書履歴明細.課金区分 AS 明細課金区分"
                    xSQL = xSQL & ",D_請求書履歴明細.調整ﾌﾗｸﾞ"
                    xSQL = xSQL & ",CASE"
                    xSQL = xSQL & " WHEN D_請求書履歴明細.前月ﾌﾗｸﾞ=1 AND D_請求書履歴明細.明細名称=''"
                    If apintLayoutFormatType = 1 Or apintLayoutFormatType = 2 Then
                        xSQL = xSQL & " THEN 90000"
                    Else
                        xSQL = xSQL & " THEN 10000"
                    End If
                    xSQL = xSQL & " ELSE D_請求書履歴明細.行番号"
                    xSQL = xSQL & " END AS 行番号"
                    xSQL = xSQL & ",D_請求書履歴明細.明細ﾌﾗｸﾞ"
                    xSQL = xSQL & "," & apstrValue & " AS 表示明細数"
                    xSQL = xSQL & ",1 AS ﾍﾟｰｼﾞ番号"
                    xSQL = xSQL & ",D_請求書履歴明細.前月ﾌﾗｸﾞ "
                    xSQL = xSQL & ",D_請求書履歴明細.個別明細"
                    xSQL = xSQL & ",'" & agvalSeikyusyoData(28, i) & "' AS 発行日"
                    If apintLayoutFormatType = 2 Then
                        xSQL = xSQL & ",'" & apstrOrderNum & "'"
                        xSQL = xSQL & "," & agvalSeikyusyoData(30, i) & " AS [10%対象合計]"
                        xSQL = xSQL & "," & agvalSeikyusyoData(31, i) & " AS [10%消費税]"
                    End If
                    xSQL = xSQL & " FROM (SELECT * FROM D_請求書履歴明細 WHERE 請求書番号 ='" & agvalSeikyusyoData(6, i) & "')"
                    xSQL = xSQL & " AS D_請求書履歴明細 "
                    xSQL = xSQL & " LEFT JOIN (SELECT * FROM D_請求書履歴 WHERE 請求書番号 ='" & agvalSeikyusyoData(6, i) & "')"
                    xSQL = xSQL & " AS D_請求書履歴"
                    xSQL = xSQL & " ON D_請求書履歴明細.請求書番号=D_請求書履歴.請求書番号 "
                    xSQL = xSQL & xWHERE
                    xSQL = xSQL & " ORDER BY"
                    xSQL = xSQL & " D_請求書履歴明細.請求書番号"
                    xSQL = xSQL & ",D_請求書履歴明細.前月ﾌﾗｸﾞ DESC"
                    xSQL = xSQL & ",D_請求書履歴明細.行番号"
                    Call csWriteDebugLog("afCreateWk-9(crw.asp)", "【SQL】" & xSQL)
					'SQL実行
					objConn.execute xSQL,lngKensuu
					If err<>0 Then
						apintErrCd = 99
						Call asDisplayMsg
						Call csOutputLogTxt(err.number, "afCreateWk-9(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
						Exit Function
					End If
					
					'食の安心情報値引き(9971)を商品数の次に表示
					xSQL = "UPDATE [SVD_請求書t] "
					xSQL = xSQL & " SET 行番号 = ("
					xSQL = xSQL & " SELECT MAX(SVD_請求書t.行番号) + 0.5"
					xSQL = xSQL & " FROM SVD_請求書t"
					xSQL = xSQL & " WHERE 明細課金区分 = 5 AND 明細名称 = '商品数' AND SESSIONID = '" & apstrSessionID & "' AND 作成日時 = '" & apstrSysDate & "')"
					xSQL = xSQL & " WHERE 行番号 = 9971.0 AND SESSIONID = '" & apstrSessionID & "' AND 作成日時 = '" & apstrSysDate & "'"
					 Call csWriteDebugLog("afCreateWk-9(crw.asp)", "【SQL】" & xSQL)
					 'SQL実行
					objConn.execute xSQL
					If err<>0 Then
						apintErrCd = 99
						Call asDisplayMsg
						Call csOutputLogTxt(err.number, "afCreateWk-9(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
						Exit Function
					End If


					'空白行の生成：明細表示件数の不足分をINSERT
			        If aglngKigyoKbn = "3" Then
						lngMeisaiCnt = clngKMeisaiCnt	'企業請求書明細表示件数
			        ElseIf  aglngKigyoKbn = "2" Then
						lngMeisaiCnt = clngGMeisaiCnt	'業者請求書明細表示件数
					Else
						lngMeisaiCnt = clngMMeisaiCnt	'ﾒｰｶｰ請求書明細表示件数
					end if

					'追加件数(請求番号単位なのでlngKensuu)を明細から減算
					' 1ページの最大明細行数になっておらず、かつ、明細行数が最大明細行数の公倍数で無い場合
					If (lngMeisaiCnt - (lngKensuu Mod lngMeisaiCnt) > 0) And ((lngKensuu Mod lngMeisaiCnt) <> 0) Then
						For idx=1 To lngMeisaiCnt - (lngKensuu Mod lngMeisaiCnt)
                            Select Case apintLayoutFormatType
                            Case 2
                                xSQL = "INSERT INTO [SVD_請求書t] ("
                            Case 1
                                xSQL = "INSERT INTO [SVD_請求書k] ("
                            Case Else
                                xSQL = "INSERT INTO SVD_請求書 ("
                            End Select
							xSQL = xSQL & "SESSIONID,作成日時,請求書番号,締ID,企業区分,企業CD,店舗CD, "
							xSQL = xSQL & "郵便番号,住所1,住所2,部署,代表者名,役職,締日, "
							xSQL = xSQL & "問合せ1,問合せ2,問合せ3,問合せ4,問合せ5,問合せ6, "
							xSQL = xSQL & "口座情報1,口座情報2,口座情報3,口座情報4, "
							xSQL = xSQL & "前月残高,当月請求額,入金予定日,備考1,備考2,備考3,名称,社名, "
							xSQL = xSQL & "前月請求金額,前月再計算請求金額,前月課金差額,入金金額, "
							xSQL = xSQL & "値引金額,振込手数料金額,自動引落区分,得意先CD, "
                            If apintLayoutFormatType = 1 Then
                                xSQL = xSQL & "明細名称,請求期間自,請求期間至,旧税率識別,明細金額,請求金額, "
                            Else
                                xSQL = xSQL & "明細名称,請求期間自,請求期間至,明細金額,請求金額, "
                            End If
							xSQL = xSQL & "単価料率,履歴課金区分,明細課金区分,調整ﾌﾗｸﾞ,行番号,明細ﾌﾗｸﾞ, "
							xSQL = xSQL & "表示明細数,ﾍﾟｰｼﾞ番号,前月ﾌﾗｸﾞ,個別明細,発行日 "
							If apintLayoutFormatType = 2 Then
							    xSQL = xSQL & ",登録番号,[10%対象合計],[10%消費税] "
							End If
							    xSQL = xSQL & ") "
							xSQL = xSQL & "VALUES ("
							xSQL = xSQL & " '" & apstrSessionID & "','" & apstrSysDate & "'"
							xSQL = xSQL & ",'" & agvalSeikyusyoData(6, i) & "'," & aplngSimeID
							xSQL = xSQL & "," & aglngKigyoKbn & "," & agvalSeikyusyoData(25, i) & "," & agvalSeikyusyoData(24, i)
							xSQL = xSQL & ",'" & agvalSeikyusyoData(0, i) & "','" & agvalSeikyusyoData(1, i) & "'"
							xSQL = xSQL & ",'" & agvalSeikyusyoData(2, i) & "','" & agvalSeikyusyoData(3, i) & "'"
							xSQL = xSQL & ",'" & agvalSeikyusyoData(4, i) & "','" & agvalSeikyusyoData(5, i) & "'"
							xSQL = xSQL & ",'" & agvalSeikyusyoData(7, i) & "'"
							xSQL = xSQL & ",'" & xvalSeiCtrlData(0, 0) & "','" & xvalSeiCtrlData(1, 0) & "'"
							xSQL = xSQL & ",'" & xvalSeiCtrlData(2, 0) & "','" & xvalSeiCtrlData(3, 0) & "'"
							xSQL = xSQL & ",'" & xvalSeiCtrlData(4, 0) & "','" & xvalSeiCtrlData(5, 0) & "'"
							xSQL = xSQL & ",'" & xvalSeiCtrlData(6, 0) & "','" & xvalSeiCtrlData(7, 0) & "'"
							xSQL = xSQL & ",'" & xvalSeiCtrlData(8, 0) & "','" & xvalSeiCtrlData(9, 0) & "'"
							xSQL = xSQL & "," & agvalSeikyusyoData(8, i) & "," & agvalSeikyusyoData(9, i) & " "
							xSQL = xSQL & ",'" & agvalSeikyusyoData(10, i) & "','" & agvalSeikyusyoData(11, i) & "' "
							xSQL = xSQL & ",'" & agvalSeikyusyoData(12, i) & "','" & agvalSeikyusyoData(13, i) & "' "
							xSQL = xSQL & ",'" & agvalSeikyusyoData(14, i) & "','" & agvalSeikyusyoData(15, i) & "' "
							xSQL = xSQL & "," & agvalSeikyusyoData(17, i) & "," & agvalSeikyusyoData(18, i) & " "
							xSQL = xSQL & "," & agvalSeikyusyoData(19, i) & "," & agvalSeikyusyoData(20, i) & " "
							xSQL = xSQL & "," & agvalSeikyusyoData(21, i) & "," & agvalSeikyusyoData(22, i) & " "
							xSQL = xSQL & "," & agvalSeikyusyoData(23, i)
							xSQL = xSQL & "," & agvalSeikyusyoData(27, i)
                            If apintLayoutFormatType = 1 Then
                                xSQL = xSQL & ",'','','','',NULL,NULL"
                            Else
                                xSQL = xSQL & ",'','','',NULL,NULL"
                            End If
							xSQL = xSQL & ",NULL,0,0,0"
							xSQL = xSQL & "," & 99999 - Clng(idx)	'予約行番号(システム明細項目1：9974)から添字値を引いて行番号とする
							xSQL = xSQL & ",0," & apstrValue & ",1,0,0,'" & agvalSeikyusyoData(28, i) & "'" 
							If apintLayoutFormatType = 2 Then
							    xSQL = xSQL & ",'" & apstrOrderNum & "'," & agvalSeikyusyoData(30, i) & "," & agvalSeikyusyoData(31, i) & " "
							End If
							xSQL = xSQL & ") "
                            Call csWriteDebugLog("afCreateWk-10(crw.asp)", "【SQL】" & xSQL)
							'SQL実行
							objConn.execute xSQL
							If err<>0 Then
								apintErrCd = 99
								Call asDisplayMsg
								Call csOutputLogTxt(err.number, "afCreateWk-10(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
								Exit Function
							End If
						Next
					End If

					'空白行追加後の明細総件数を取得 ⇒ 明細行数の倍数
					apstrValue = 0
					xSQL = ""
					xSQL = xSQL & "SELECT COUNT(*)"
					Select Case apintLayoutFormatType
                        Case 2
                            xSQL = xSQL & "  FROM [SVD_請求書t] WITH(NOLOCK) "
                        Case 1
                            xSQL = xSQL & "  FROM [SVD_請求書k] WITH(NOLOCK) "
                        Case Else
                            xSQL = xSQL & "  FROM SVD_請求書"
                    End Select
					xSQL = xSQL & " WHERE SESSIONID = '" & apstrSessionID & "'"
					xSQL = xSQL & "   AND 作成日時 = '" & apstrSysDate & "'"
					xSQL = xSQL & "   AND 請求書番号 = '" & agvalSeikyusyoData(6, i) & "'"
                    Call csWriteDebugLog("afCreateWk-11(crw.asp)", "【SQL】" & xSQL)
					'SQL実行
					Select Case (cfGetSearchData(xSQL, apstrValue, False))
						Case SQL_NG
							apintErrCd = 99
							Call asDisplayMsg
							Call csOutputLogTxt(err.number, "afCreateWk-11(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
							Exit Function
					End Select	

					'複数ページにまたがる場合のみ、ページ番号を振る
					If apstrValue > lngMeisaiCnt Then
						'SQL文作成
						xSQL = ""
						xSQL = xSQL & "SELECT 請求書番号"
						xSQL = xSQL & "     , 行番号"
						xSQL = xSQL & "     , 前月ﾌﾗｸﾞ"
						Select Case apintLayoutFormatType
                            Case 2
                                xSQL = xSQL & "  FROM [SVD_請求書t] WITH(NOLOCK) "
                            Case 1
                                xSQL = xSQL & "  FROM [SVD_請求書k] WITH(NOLOCK) "
                            Case Else
                                xSQL = xSQL & "  FROM SVD_請求書"
                        End Select
						xSQL = xSQL & " WHERE SESSIONID = '" & apstrSessionID & "'"
						xSQL = xSQL & "   AND 作成日時 = '" & apstrSysDate & "'"
						xSQL = xSQL & "   AND 請求書番号 = '" & agvalSeikyusyoData(6, i) & "'"
						xSQL = xSQL & " ORDER BY"
						xSQL = xSQL & "       請求書番号, 前月ﾌﾗｸﾞ DESC, 行番号"
                        Call csWriteDebugLog("afCreateWk-12(crw.asp)", "【SQL】" & xSQL)
						'SQL実行
						Select Case cfMkArraySearchData(xSQL, agintSeikyuMeiCnt, agvalSeikyuMeiData, False)
							Case SQL_DATA_NONE,SQL_DATA_DEL
								apintErrCd = 1
								Call asDisplayMsg
								Exit Function
							Case SQL_NG
							    apintErrCd = 99
								Call asDisplayMsg
								Call csOutputLogTxt(err.number, "afCreateWk-12(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
							    Exit Function
							Case else
								idx2=0
								xPage=2
								'2ページ目からループ
								For idx=lngMeisaiCnt To UBound(agvalSeikyuMeiData,2)
									idx2=idx2+1
									'SQL文作成
									Select Case apintLayoutFormatType
                                    Case 2
                                        xSQL = "UPDATE [SVD_請求書t] "
                                    Case 1
                                        xSQL = "UPDATE [SVD_請求書k] "
                                    Case Else
                                        xSQL = "UPDATE SVD_請求書 "
                                    End Select
									xSQL = xSQL & "SET ﾍﾟｰｼﾞ番号=" & xPage & " "
									xSQL = xSQL & "WHERE SESSIONID='" & apstrSessionID & "' "
									xSQL = xSQL & "AND 作成日時='" & apstrSysDate & "' "
									xSQL = xSQL & "AND 請求書番号='" & agvalSeikyuMeiData(0, idx) & "' "
									xSQL = xSQL & "AND 行番号=" & agvalSeikyuMeiData(1, idx) & " "
									xSQL = xSQL & "AND 前月ﾌﾗｸﾞ=" & agvalSeikyuMeiData(2, idx) & " "
                                    Call csWriteDebugLog("afCreateWk-13(crw.asp)", "【SQL】" & xSQL)
									'SQL実行
									objConn.execute xSQL
									If err<>0 Then
										apintErrCd = 99
										Call asDisplayMsg
										Call csOutputLogTxt(err.number, "afCreateWk-13(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
										Exit Function
									End If

									'ページブレイクの判断：明細件数を超えたらページ番号＋1
									If idx2=lngMeisaiCnt Then
										xPage=xPage+1
										idx2=0
									End If
								Next
						End Select
					End If

					lngKensuuT = lngKensuuT + lngKensuu	'総件数の積上げ
				Next
				'△△△△△△△△△△△△ 請求情報別ループ処理 △△△△△△△△△△△△
		End Select

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'請求対象月末日の次月をセット
		apstrSeiYMD = cstr(DATEADD("d",-1,cstr(DATEADD("m",2,LEFT(apstrSeiYMD,7) & "/01"))))
		'締IDの次月をセット
		aplngSimeID = aglngKigyoKbn & LEFT(apstrSeiYMD,4) & MID(apstrSeiYMD,6,2) & RIGHT(apstrSeiYMD,2)
	Next
	'▲▲▲▲▲▲▲▲▲▲▲▲ 請求月別ループ処理 ▲▲▲▲▲▲▲▲▲▲▲▲
	
	'◆◆発行/再発行した時◆◆
	'請求履歴（発行ﾌﾗｸﾞ）更新
	If CStr(Request("hidWebFlg")) <> "1" Then '管理者請求機能
		xSQL = ""
        xSQL = xSQL & "UPDATE D_請求書履歴 "
        xSQL = xSQL & "   SET 発行ﾌﾗｸﾞ = 1 "
        xSQL = xSQL & " WHERE D_請求書履歴.発行ﾌﾗｸﾞ = 0"
        xSQL = xSQL & " AND EXISTS "
        xSQL = xSQL & "(SELECT *"
        Select Case apintLayoutFormatType
        Case 2
            xSQL = xSQL & " FROM [SVD_請求書t] AS ワーク WITH(NOLOCK) "
        Case 1
            xSQL = xSQL & " FROM [SVD_請求書k] AS ワーク WITH(NOLOCK) "
        Case Else
            xSQL = xSQL & " FROM [SVD_請求書] AS ワーク WITH(NOLOCK) "
        End Select
        xSQL = xSQL & " WHERE ワーク.SESSIONID = '" & apstrSessionID & "'"
        xSQL = xSQL & " AND ワーク.作成日時 = '" & apstrSysDate & "'"
        xSQL = xSQL & " AND D_請求書履歴.請求書番号 = ワーク.請求書番号"
        xSQL = xSQL & ")"
        Call csWriteDebugLog("afCreateWk-14(crw.asp)", "【SQL】" & xSQL)
		'SQL実行
		objConn.execute xSQL
		If err<>0 Then
			apintErrCd = 99
			Call asDisplayMsg
			Call csOutputLogTxt(err.number, "afCreateWk-14(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
			Exit Function
		End If
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'D_WEB請求発行（更新日付）更新
	If CStr(Request("hidWebFlg")) = "1" Then
		'ﾕｰｻﾞ機能
		If CStr(Session("ComType")) <> "1" Then
			'管理者での操作でないとき
			
			xSQL = ""
			xSQL = xSQL & "SELECT 請求書番号"
			xSQL = xSQL & "     , 企業区分"
			xSQL = xSQL & "     , 企業CD"
			Select Case apintLayoutFormatType
            Case 2
                xSQL = xSQL & " FROM [SVD_請求書t] WITH(NOLOCK) "
            Case 1
                xSQL = xSQL & " FROM [SVD_請求書k] WITH(NOLOCK) "
            Case Else
                xSQL = xSQL & " FROM SVD_請求書"
            End Select
			xSQL = xSQL & " WHERE SESSIONID = " & apstrSessionID
			xSQL = xSQL & "   AND 作成日時 = '" & apstrSysDate & "'"
			xSQL = xSQL & " GROUP BY"
			xSQL = xSQL & "       請求書番号,企業区分,企業CD "
            Call csWriteDebugLog("afCreateWk-15(crw.asp)", "【SQL】" & xSQL)
            
			Select Case cfMkArraySearchData(xSQL, agintSeikyusyoCnt, agvalSeikyusyoData, False)
				Case SQL_NG
					apintErrCd = 99
					Call asDisplayMsg
					Call csOutputLogTxt(err.number, "afCreateWk-15(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
					Exit Function
				Case SQL_SUCCESS
					'◆◆◆ トランザクション開始 ◆◆◆
					objConn.BeginTrans
					
					For i = 0 To UBound(agvalSeikyusyoData,2)
						xSQL = ""
						xSQL = xSQL & "SELECT 請求書番号"
						xSQL = xSQL & "  FROM D_WEB請求発行"
						xSQL = xSQL & " WHERE D_WEB請求発行.請求書番号 = '" & agvalSeikyusyoData(0,i) & "'"
						xSQL = xSQL & "   AND D_WEB請求発行.企業区分 = " & agvalSeikyusyoData(1,i)
						xSQL = xSQL & "   AND D_WEB請求発行.企業CD = " & agvalSeikyusyoData(2,i)
                        Call csWriteDebugLog("afCreateWk-16(crw.asp)", "【SQL】" & xSQL)
						Select Case cfMkArraySearchData(xSQL, apintMeisaiCnt, apintData, False)
							Case SQL_NG
								apintErrCd = 99
								Call asDisplayMsg
								Call csOutputLogTxt(err.number, "afCreateWk-16(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
								Exit Function
							Case SQL_DATA_NONE
								xSQL = ""
								xSQL = xSQL & "INSERT INTO D_WEB請求発行 ("
								xSQL = xSQL & "       請求書番号"
								xSQL = xSQL & "     , 企業区分"
								xSQL = xSQL & "     , 企業CD"
								xSQL = xSQL & "     , ﾕｰｻﾞID"
								xSQL = xSQL & "     , 更新日付"
								xSQL = xSQL & ") VALUES ("
								xSQL = xSQL & "       '" & agvalSeikyusyoData(0,i) & "'"
								xSQL = xSQL & "     , " & agvalSeikyusyoData(1,i)
								xSQL = xSQL & "     , " & agvalSeikyusyoData(2,i)
								xSQL = xSQL & "     , '" & Session("LogonID")  & "'"
								xSQL = xSQL & "     , '" & cfSetDatetime() & "'"
								xSQL = xSQL & ")"
                                Call csWriteDebugLog("afCreateWk-17(crw.asp)", "【SQL】" & xSQL)
								objConn.execute xSQL
								If err<>0 Then
									apintErrCd = 99
									'◆◆◆ ロールバック ◆◆◆
									objConn.RollbackTrans
									Call asDisplayMsg
									Call csOutputLogTxt(err.number, "afCreateWk-17(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gdr060")
									Exit Function
								End If
						End Select			
					Next
					
					'◆◆◆ コミット ◆◆◆
					objConn.CommitTrans
			End Select
			
		End If
	End If
	
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 002
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*				: 2010/04/09 Ver 002 SVF化 by 鈴木
'*              : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 23.7.13 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & ", CASE WHEN IsNull(社名, '') = '' THEN 名称 ELSE 社名 END AS 表示名称1"
	xSql = xSql & ", RTrim(LTrim(部署 + ' ' + 役職 + ' ' + 代表者名)) AS 表示名称2"
	xSql = xSql & ", CASE WHEN (IsNull(役職, '') <> '' OR IsNull(代表者名, '') <> '') THEN '様' ELSE '御中' END AS 表示名称3"
	xSql = xSql & ", 請求書番号+Convert(Varchar, ﾍﾟｰｼﾞ番号) AS 合成CD"
	xSql = xSql & ", 入金金額+値引金額+振込手数料金額 AS 今回入金額"
	If apintLayoutFormatType = 2 Then
	    xSql = xSql & ", 前月残高-(入金金額+値引金額+振込手数料金額) AS 繰越残高"
	Else
	    xSql = xSql & ", 前月残高+前月課金差額-(入金金額+値引金額+振込手数料金額) AS 繰越残高"
	    xSql = xSql & ", 前月課金差額 AS 前回請求修正額"
	    xSql = xSql & ", 前月残高+前月課金差額 AS 修正後前回請求額"
	End If
	    xSql = xSql & ", 前月残高 AS 前回請求額"
	If apintLayoutFormatType = 2 Then
	    xSql = xSql & ", [10%対象合計]+[10%消費税] AS 今回請求額"
	    xSql = xSql & ", 前月残高-(入金金額+値引金額+振込手数料金額)+[10%対象合計]+[10%消費税] AS 合計請求額"
	Else
	    xSql = xSql & ", 当月請求額 AS 今回請求額"
	    xSql = xSql & ", 前月残高+前月課金差額-(入金金額+値引金額+振込手数料金額)+当月請求額 AS 合計請求額"
	End If
	Select Case apintLayoutFormatType
    Case 2
        xSQL = xSQL & " FROM [SVD_請求書t] WITH(NOLOCK) "
    Case 1
        xSQL = xSQL & " FROM [SVD_請求書k] WITH(NOLOCK) "
    Case Else
        xSQL = xSQL & " FROM SVD_請求書 WITH(NOLOCK)"
    End Select
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'" 
	xSql = xSql & " ORDER BY 請求書番号,前月ﾌﾗｸﾞ DESC,行番号"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	If aglngKigyoKbn = "3" Then	'企業
		'企業請求の場合
		if CStr(Request("hidWebFlg")) = "1" then 'ﾕｰｻﾞ機能
            Select Case apintLayoutFormatType
            Case 2
                xobjSvf.pLayoutFileName = "gdr100t_1.xml"
            Case 1
                xobjSvf.pLayoutFileName = "gdr100k_1.xml"
            Case Else
                xobjSvf.pLayoutFileName = "gdr100_1.xml"
            End Select
		else
            Select Case apintLayoutFormatType
            Case 2
                xobjSvf.pLayoutFileName = "gdr060t_1.xml"
            Case 1
                xobjSvf.pLayoutFileName = "gdr060k_1.xml"
            Case Else
                xobjSvf.pLayoutFileName = "gdr060_1.xml"
            End Select
        End If
	Else
		'仕入先、メーカー請求の場合
		if CStr(Request("hidWebFlg")) = "1" then 'ﾕｰｻﾞ機能
            Select Case apintLayoutFormatType
            Case 2
                xobjSvf.pLayoutFileName = "gdr100t_2.xml"
            Case 1
                xobjSvf.pLayoutFileName = "gdr100k_2.xml"
            Case Else
                xobjSvf.pLayoutFileName = "gdr100_2.xml"
            End Select
		else
            Select Case apintLayoutFormatType
            Case 2
                xobjSvf.pLayoutFileName = "gdr060t_2.xml"
            Case 1
                xobjSvf.pLayoutFileName = "gdr060k_2.xml"
            Case Else
                xobjSvf.pLayoutFileName = "gdr060_2.xml"
            End Select
		end if
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	'xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "Text表示順" , "コード順"
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")

	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
		
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
ajButtonOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(True, "opener.parent.fraMeisai.afPreview()")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	'正常終了
	afOpenRpt = True
End Function
%>



<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*            : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'************************************************************************
	Dim xMsg
	
	If apintErrCd <> 99 Then
		'操作監視履歴に終了時間を登録
		If (PG_KANSHI="ON") Then
			Call cfSrchWriteEndLog(False, cfSetDatetime())
		End If
	End If
	
	Select Case apintErrCd
		Case 1
			xMsg = "該当データはありませんでした"
		Case 10
			xMsg = "請求コントロールマスタに設定がありませんでした"
		Case 20
			xMsg = "軽減税率開始前と後の帳票が指定されているため出力できません。再度条件を指定してください。"
		Case 21
			xMsg = "適格請求書開始前と後の帳票が指定されているため出力できません。再度条件を指定してください。"
		Case 99
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select	

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<body onload="ajButtonOn()">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<font color="red"><strong><%=xMsg%></strong></font><p>
		<form target="RptFrame">
			<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<% 
End Sub
%>
