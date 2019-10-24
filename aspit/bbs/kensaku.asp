<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴    : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴　  : Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************
%>
<%
	'■ 定数宣言
	
	'■ 変数宣言
	Dim apintMsgCd		'エラーメッセージ
	Dim apstrSysDate	'ワーク操作用作成日時
	'表示切替フラグ
	Dim apintDispMode	'表示モード
						'  1:初期表示 ⇒ 項目ごとの初期値を表示
						'  2:遷移表示 ⇒ 投稿画面・詳細画面からの遷移、保持検索条件を表示＆前回検索条件での検索結果表示
	Dim apstrtProcid	'PGIDを設定
	Dim apstrtSessionId	'SessionIdを設定
	
	'初期表示値
	Dim apstrKeyword			'キーワード
	Dim apintKeywordRdoAnd		'キーワードのAND/OR条件(0:AND、1:OR)
	Dim apblnKeywordChkTitle	'キーワードのチェックボックス(タイトル)
	Dim apblnKeywordChkNaiyou	'キーワードのチェックボックス(内容)
	Dim apblnKeywordChkToukou	'キーワードのチェックボックス(投稿者)
	Dim apintFromYear			'掲載期間開始年
	Dim apintFromMonth			'掲載期間開始月
	Dim apintFromDay			'掲載期間開始日
	Dim apintToYear				'掲載期間終了年
	Dim apintToMonth			'掲載期間終了月
	Dim apintToDay				'掲載期間終了日
	Dim apblnSearchChkImportant	'検索対象のチェックボックス(重要)
	Dim apblnSearchChkFile		'検索対象のチェックボックス(添付資料あり)
	Dim apblnSearchChkUnread	'検索対象のチェックボックス(未読)
	Dim apblnSearchChkUnanswer	'検索対象のチェックボックス(未回答)
	Dim apblnSearchChkWait		'検索対象のチェックボックス(回答待ち)
	Dim apstrPrevSqlWhere		'前回検索条件SQL文
	Dim apintAmountUnanswer		'未回答件数
	Dim apintAmountWait			'回答待ち件数
	
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

// クッキー保存(表示件数)
function asSaveCookieDispNum(vDispNum)
{		
	csSetCookie("bbs_DispNum",vDispNum);
}

// クッキー取得
function asSetCookieToForm()
{
	// 表示件数取得(初期値:10)
	var xKensu = csGetCookie("bbs_DispNum");
	if (xKensu==""){xKensu=10;}
	frmKensaku.selDispNum.value = xKensu;
}

// 『検索』ボタン押下処理
function afOnclickSearch()
{
	var xDateCompareFlg = 1;
	
	// ◆ 入力チェック ◆
	// キーワード - SQL不正文字列チェック
	<% csChkSQL "document.frmKensaku.txtKeyword" %>
	// キーワード(チェック) - キーワード入力時に未チェックの場合エラー
	if (document.frmKensaku.txtKeyword.value != "") {
		var flagErr = true;
		if (document.frmKensaku.chkKeywordTitle.checked == true) {
			flagErr = false;
		}
		if (document.frmKensaku.chkKeywordNaiyou.checked == true) {
			flagErr = false;
		}
		if (document.frmKensaku.chkKeywordToukou.checked == true) {
			flagErr = false;
		}
		if (flagErr == true) {
			alert('キーワード入力時は、キーワード検索対象を選択してください');
			return false;
		}
	}
	// 掲載期間(開始) - 日付妥当性チェック(入力がある場合のみ)
	if ((frmKensaku.selFromYear.selectedIndex != 0) || (frmKensaku.selFromMonth.selectedIndex != 0) || (frmKensaku.selFromDay.selectedIndex != 0)) {
		<% csChkDate "frmKensaku.selFromYear","frmKensaku.selFromMonth","frmKensaku.selFromDay" %>
	} else {
		xDateCompareFlg = 0
	}
	// 掲載期間(終了) - 日付妥当性チェック(入力がある場合のみ)
	if ((frmKensaku.selToYear.selectedIndex != 0) || (frmKensaku.selToMonth.selectedIndex != 0) || (frmKensaku.selToDay.selectedIndex != 0)) {
		<% csChkDate "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
	} else {
		xDateCompareFlg = 0
	}
	// 掲載期間 - 前後チェック(開始・終了ともに入力がある場合のみ)
	if (xDateCompareFlg == 1) {
		<% csDatecompare "frmKensaku.selFromYear","frmKensaku.selFromMonth","frmKensaku.selFromDay","frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
	}
	
}

// 『投稿』ボタン押下処理
function afOnclickToukou()
{
	document.frmKensaku.target = "_parent";
	document.frmKensaku.action = "toukou.asp";
	document.frmKensaku.submit();
}

-->
</SCRIPT>
</HEAD>

<%
	'クッキー処理関数呼び出し
	Call csSetCookie
	Call csGetCookie
	
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	
	'◆ 引継値を取得
	'表示モードフラグ
	apintDispMode = 1
	If Request("hidDispMode") <> "" Then
		apintDispMode = CInt(Request("hidDispMode"))
	End If
	apstrtProcid	 = Request("hidProcid")			'PGIDを取得
	
	apstrtSessionId	 = Session.SessionID		'SessionIDを取得
	apstrSysDate = cfSetDateTime()
	
	'◆ 未回答・回答待ち件数を求める
	If CInt(Session("ComType")) <> CInt(CON_ASPIT) Then
		'ASPIT管理者以外のみ実行
		If Not afGetAnswerAmount Then
			'処理エラー
			Call asMessageHTML()
			Exit Sub
		End If
	End If
	
	'◆ 表示初期値を取得
	Call asGetInitData()
	
	'◆ HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetAnswerAmount
'************************************************************************
'*  関数名　　: Function afGetAnswerAmount() 
'*  版数　　　: 001
'*  機能概要　: 未回答・回答待ち件数取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xSql
	Dim xarrData()
	Dim xintComType
	
	afGetAnswerAmount = False
	
	'ログイン企業区分の設定
	xintComType = CInt(Session("ComType"))
	If xintComType = 4 Then
		'企業店舗ログイン時は企業本部ログインと同じ区分にする
		xintComType = 3
	End If
	
	'%%%%%%%%%%% ① 未回答件数取得(自分宛の要回答投稿・回答のうち未回答のデータが存在する投稿番号の数) %%%%%%%%%%%
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "  FROM M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MP_掲示板新規"
	xSql = xSql & "    ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
	xSql = xSql & " WHERE M_掲示板ｽﾃｰﾀｽ.連番           = 0"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ       = 0"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintComType
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
	If (apstrtProcid = "bbs") Then
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 9"
	Else
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 99"
	End If
	xSql = xSql & "   AND MP_掲示板新規.要回答ﾌﾗｸﾞ      = 1"
	xSql = xSql & "   AND (   MP_掲示板新規.企業区分 <> " & xintComType
	xSql = xSql & "        OR MP_掲示板新規.企業CD   <> " & Session("ComCd")
	xSql = xSql & "        OR MP_掲示板新規.店舗CD   <> " & Session("BrcCd")
	xSql = xSql & "       )"
	xSql = xSql & "   AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND MP_掲示板新規.掲載期間終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       MP_掲示板回答.投稿番号"
	xSql = xSql & "  FROM MP_掲示板回答"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MP_掲示板新規"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
	xSql = xSql & " WHERE MP_掲示板回答.要回答ﾌﾗｸﾞ     = 1"
	xSql = xSql & "   AND MP_掲示板回答.回答ﾌﾗｸﾞ       = 0"
	xSql = xSql & "   AND MP_掲示板回答.回答先企業区分 = " & xintComType
	xSql = xSql & "   AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "   AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
	If (apstrtProcid = "bbs") Then
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 9"
	Else
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 99"
	End If
	xSql = xSql & "   AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND MP_掲示板新規.掲載期間終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintAmountUnanswer, xarrData, True)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "kensaku.asp", "afGetAnswerAmount", xSql, apstrtProcid)
			Exit Function
	End Select
	
	'変数クリア
	Erase xarrData
	
	'%%%%%%%%%%% ② 回答待ち件数取得(自投稿・自回答のうち、要回答かつ未回答のデータが存在する投稿番号の数) %%%%%%%%%%%
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "  FROM M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MP_掲示板新規"
	xSql = xSql & "    ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
	xSql = xSql & " WHERE M_掲示板ｽﾃｰﾀｽ.連番           = 0"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ       = 0"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元企業区分 = " & xintComType
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元企業CD   = " & Session("ComCd")
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD   = " & Session("BrcCd")
	If (apstrtProcid = "bbs") Then
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 9"
	Else
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 99"
	End If
	xSql = xSql & "   AND MP_掲示板新規.要回答ﾌﾗｸﾞ      = 1"
	xSql = xSql & "   AND MP_掲示板新規.企業区分        = " & xintComType
	xSql = xSql & "   AND MP_掲示板新規.企業CD          = " & Session("ComCd")
	xSql = xSql & "   AND MP_掲示板新規.店舗CD          = " & Session("BrcCd")
	xSql = xSql & "   AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND MP_掲示板新規.掲載期間終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       MP_掲示板回答.投稿番号"
	xSql = xSql & "  FROM MP_掲示板回答"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MP_掲示板新規"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
	xSql = xSql & " WHERE MP_掲示板回答.要回答ﾌﾗｸﾞ      = 1"
	xSql = xSql & "   AND MP_掲示板回答.回答ﾌﾗｸﾞ        = 0"
	xSql = xSql & "   AND MP_掲示板回答.回答元企業区分  = " & xintComType
	xSql = xSql & "   AND MP_掲示板回答.回答元企業CD    = " & Session("ComCd")
	xSql = xSql & "   AND MP_掲示板回答.回答元店舗CD    = " & Session("BrcCd")
	If (apstrtProcid = "bbs") Then
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 9"
	Else
		xSql = xSql & "   AND MP_掲示板新規.掲示板種類    = 99"
	End If
	xSql = xSql & "   AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND MP_掲示板新規.掲載期間終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "   AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintAmountWait, xarrData, True)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "kensaku.asp", "afGetAnswerAmount", xSql, apstrtProcid)
			Exit Function
	End Select
	
	'正常終了
	afGetAnswerAmount = True
End Function
%>


<%
Sub asGetInitData
'************************************************************************
'*  関数名　　: Sub asGetInitData() 
'*  版数　　　: 001
'*  機能概要　: 初期表示値取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	
	'初期表示値設定処理
	Select Case apintDispMode
		Case 1
			'★ 初期表示の場合
			apstrKeyword            = ""
			apintKeywordRdoAnd	    = 1
			apblnKeywordChkTitle    = False
			apblnKeywordChkNaiyou	= False
			apblnKeywordChkToukou	= False
			apintFromYear			= CInt( Left(Format(Now(), "yyyymmdd"), 4))
			apintFromMonth			= CInt(  Mid(Format(Now(), "yyyymmdd"), 5, 2))
			apintFromDay			= CInt(Right(Format(Now(), "yyyymmdd"), 2))
			apintToYear				= CInt( Left(Format(Now(), "yyyymmdd"), 4))
			apintToMonth			= CInt(  Mid(Format(Now(), "yyyymmdd"), 5, 2))
			apintToDay				= CInt(Right(Format(Now(), "yyyymmdd"), 2))
			apblnSearchChkImportant	= False
			apblnSearchChkFile		= False
			apblnSearchChkUnread	= False
			apblnSearchChkUnanswer	= False
			apblnSearchChkWait		= False
			apstrPrevSqlWhere       = ""
		Case 2
			'★ 遷移表示の場合
			apstrKeyword            = Request("hidKeyWord")
			If Request("hidKeyWordRdoAnd") <> "" Then
				apintKeywordRdoAnd	    = CInt(Request("hidKeyWordRdoAnd"))
			Else
				apintKeywordRdoAnd	    = 1
			End If
			apblnKeywordChkTitle    = (Request("hidKeyWordChkTitle") = "on")
			apblnKeywordChkNaiyou	= (Request("hidKeyWordChkNaiyou") = "on")
			apblnKeywordChkToukou	= (Request("hidKeyWordChkToukou") = "on")
			apintFromYear           = 0
			apintFromMonth          = 0
			apintFromDay            = 0
			apintToYear             = 0
			apintToMonth            = 0
			apintToDay              = 0
			If Request("hidFromYear") <> "" Then
				apintFromYear  = CInt(Request("hidFromYear"))
			End If
			If Request("hidFromMonth") <> "" Then
				apintFromMonth = CInt(Request("hidFromMonth"))
			End If
			If Request("hidFromDay") <> "" Then
				apintFromDay   = CInt(Request("hidFromDay"))
			End If
			If Request("hidToYear") <> "" Then
				apintToYear    = CInt(Request("hidToYear"))
			End If
			If Request("hidToMonth") <> "" Then
				apintToMonth   = CInt(Request("hidToMonth"))
			End If
			If Request("hidToDay") <> "" Then
				apintToDay     = CInt(Request("hidToDay"))
			End If
			apblnSearchChkImportant	= (Request("hidChkImportant") = "on")
			apblnSearchChkFile		= (Request("hidChkFile") = "on")
			apblnSearchChkUnread	= (Request("hidChkUnread") = "on")
			apblnSearchChkUnanswer	= (Request("hidChkUnanswer") = "on")
			apblnSearchChkWait		= (Request("hidChkWait") = "on")
			apstrPrevSqlWhere       = Request("hidPrevSqlWhere")
	End Select
	
End Sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
Dim xIdx			'ループカウンタ
Dim xTblHeight

	xTblHeight = ""
	Select Case Cstr(Trim(Session("LogonDevice")))
		Case G_CON_IPHONE
			'iPhone時はﾃｰﾌﾞﾙ高さ固定(※横長にした時表示できるようにするため)
			xTblHeight = "height='420'"
	End Select
%>
<BODY style="margin:0px;" onload="asSetCookieToForm();frmKensaku.submit();">

<TABLE cellspacing="0" cellpadding="0" border="0" <%=xTblHeight%>>
<%'******** ヘッダ画像 ********%>
<TR>
	<%If (apstrtProcid = "bbs") Then%>
	<TD><IMG src="../Image/header/bbs_meisai.gif" width="776" height="55"></TD>
	<%Else%>
	<TD><IMG src="../Image/header/intra_meisai.gif" width="776" height="55"></TD>
	<%End If%>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** Topボタン ********%>
<TR>
	<TD align="left">
		<TABLE width="750" border="0" cellspacing="0" cellpadding="0"> 
		<TR>
			<TD width="15%" align="center"> 
				<form name="frmTop" action="../portal/default.asp" method="post" target="_parent">
					<INPUT type="image" src="../Image/button/top-go.gif" width="85" height="27">
				</form>
			</TD>
			<TD width="85%">
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** 投稿ボタン（管理者ログイン時非表示） ********%>
<%If CInt(Session("ComType")) <> CInt(CON_ASPIT) Then%>
<TR>
	<TD style="text-align:right">
		<TABLE>
		<TR>
			<INPUT type="image" width="85" height="27" name="btnToukou" src="../Image/button/toukou.gif" value="投稿" onclick="document.frmToukou.submit();">
		</TR>
		</TABLE>
	</TD>
</TR>
<%End If%>
<%'******** 検索条件入力フォーム ********%>
<TR>
	<TD style="text-align:center">
		<form name="frmKensaku" action="meisai.asp?hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" target="fraMeisai" onsubmit="frmKensaku.hidDispMode.value=2;return afOnclickSearch();">
		<TABLE>
		<%'======== 入力フォーム ========%>
		<TR>
			<TD style="text-align:center">
				<TABLE width="700">
				<%'-------- 表示件数 --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="middle">
						表示件数
					</TD>
					<TD nowrap width="*" align="left" valign="middle">
						<SELECT name="selDispNum" onChange="asSaveCookieDispNum(this.value)">
							<OPTION value="10" selected>10</OPTION>
							<OPTION value="20">20</OPTION>
							<OPTION value="50">50</OPTION>
							<OPTION value="100">100</OPTION>
							<OPTION value="150">150</OPTION>
							<OPTION value="200">200</OPTION>
						</SELECT>件
					</TD>
				</TR>
				<TR>
					<TD style="height:5px;"></TD>
				</TR>
				<%'-------- キーワード --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="middle">
						キーワード
					</TD>
					<TD nowrap width="*" align="left" valign="middle">
						<INPUT type="text" name="txtKeyword" size="80" maxlength="100" value="<% cwStr(apstrKeyword)%>">
						<INPUT type="radio" name="rdoKeywordAnd" value="0" onclick="frmKensaku.hidKeywordAnd.value=this.value" <%If apintKeywordRdoAnd = 0 Then Response.Write("checked")%>>&nbsp;AND
						<INPUT type="radio" name="rdoKeywordAnd" value="1" onclick="frmKensaku.hidKeywordAnd.value=this.value" <%If apintKeywordRdoAnd = 1 Then Response.Write("checked")%>>&nbsp;OR
						<INPUT type="hidden" name="hidKeywordAnd" value="<%= apintKeywordRdoAnd%>">
					</TD>
				</TR>
				<%'-------- キーワード(チェック) --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="middle">
						&nbsp;
					</TD>
					<TD nowrap width="*" align="left" valign="middle">
						<INPUT type="checkbox" name="chkKeywordTitle" <%If apblnKeywordChkTitle  Then Response.Write("checked")%>>&nbsp;タイトル&nbsp;&nbsp;
						<INPUT type="checkbox" name="chkKeywordNaiyou" <%If apblnKeywordChkNaiyou Then Response.Write("checked")%>>&nbsp;内容&nbsp;&nbsp;
						<INPUT type="checkbox" name="chkKeywordToukou" <%If apblnKeywordChkToukou Then Response.Write("checked")%>>&nbsp;投稿者
					</TD>
				</TR>
				<TR>
					<TD style="height:5px;"></TD>
				</TR>
				<%'-------- 掲載日 --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="middle">
						掲載日
					</TD>
					<TD nowrap width="*" align="left" valign="middle">
						<%'開始年月日%>
						<SELECT name="selFromYear">
							<OPTION value></OPTION>
							<%For xIdx = (CInt(Left(Format(Now(),"yyyymmdd"),4)) - 2) To (CInt(Left(Format(Now(),"yyyymmdd"),4)) + 1)%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintFromYear Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>年
						<SELECT name="selFromMonth">
							<OPTION value></OPTION>
							<%For xIdx = 1 To 12%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintFromMonth Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>月
						<SELECT name="selFromDay">
							<OPTION value></OPTION>
							<%For xIdx = 1 To 31%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintFromDay Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>日&nbsp;～&nbsp;
						<%'終了年月日%>
						<SELECT name="selToYear">
							<OPTION value></OPTION>
							<%For xIdx = (CInt(Left(Format(Now(),"yyyymmdd"),4)) - 2) To (CInt(Left(Format(Now(),"yyyymmdd"),4)) + 1)%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintToYear Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>年
						<SELECT name="selToMonth">
							<OPTION value></OPTION>
							<%For xIdx = 1 To 12%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintToMonth Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>月
						<SELECT name="selToDay">
							<OPTION value></OPTION>
							<%For xIdx = 1 To 31%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintToDay Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>日
					</TD>
				</TR>
				<TR>
					<TD style="height:5px;"></TD>
				</TR>
				<%'-------- 検索対象 --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="top">
						<p style="margin-top:8px;">検索対象</p>
					</TD>
					<TD nowrap width="*" align="left" valign="middle">
						<TABLE width="360px">
						<TR>
							<TD nowrap width="120px" align="left" valign="top">
								<INPUT type="checkbox" name="chkSearchImportant" <%If apblnSearchChkImportant Then Response.Write("checked")%>>&nbsp;重要&nbsp;<img src="../Image/mark/caution.gif" style="margin-bottom:-3px;" WIDTH="5" HEIGHT="16">
							</TD>
							<TD nowrap width="120px" align="left" valign="top">
								<INPUT type="checkbox" name="chkSearchFile" <%If apblnSearchChkFile Then Response.Write("checked")%>>&nbsp;添付資料有&nbsp;<img src="../Image/mark/file.gif" style="margin-bottom:-3px;" WIDTH="12" HEIGHT="15">
							</TD>
							<TD nowrap width="120px" align="left" valign="top">
								&nbsp;
							</TD>
						</TR>
						<TR>
							<TD nowrap width="120px" align="left" valign="top">
								<INPUT type="checkbox" name="chkSearchUnread" <%If apblnSearchChkUnread Then Response.Write("checked")%>>&nbsp;未読
							</TD>
							<TD nowrap width="120px" align="left" valign="top">
								<INPUT type="checkbox" name="chkSearchUnanswer" <%If apblnSearchChkUnanswer Then Response.Write("checked")%>>&nbsp;未回答&nbsp;<img src="../Image/mark/arrow_red.gif" style="margin-bottom:-3px;" WIDTH="18" HEIGHT="16">
							</TD>
							<TD nowrap width="120px" align="left" valign="top">
								<INPUT type="checkbox" name="chkSearchWait" <%If apblnSearchChkWait Then Response.Write("checked")%>>&nbsp;回答待ち&nbsp;<img src="../Image/mark/arrow_yellow.gif" style="margin-bottom:-3px;" WIDTH="18" HEIGHT="16">
							</TD>
						</TR>
						</TABLE>
					</TD>
				</TR>
				<TR>
					<TD style="height:5px;"></TD>
				</TR>
				<%'-------- 検索ボタン --------%>
				<TR>
					<TD nowrap width="13%" align="left" valign="middle">
						&nbsp;
					</TD>	
					<TD nowrap width="*" align="left" valign="top">
						<TABLE width="100%">
						<TR>
							<TD nowrap width="250px" align="left">
								<INPUT type="checkbox" name="chkSearchAgain">&nbsp;検索結果から、さらに絞り込み検索
							</TD>
							<TD nowrap width="*" align="left">
								<INPUT type="image" width="85" height="27" name="btnToukou" src="../Image/button/kensaku.gif" value="検索" onclick="frmKensaku.hidDispMode.value=2;frmKensaku.hidBBSAllCd.value='';return afOnclickSearch();">
							</TD>
						</TR>
						</TABLE>
					</TD>
				</TR>
				</TABLE>
			</TD>
		</TR>
		</TABLE>
		<%'======== hidden項目 ========%>
		<INPUT type="hidden" name="hidDispMode"     value="1">
		<INPUT type="hidden" name="hidPrevSqlWhere" value="<%= apstrPrevSqlWhere%>">
		<INPUT type="hidden" name="hidBBSAllCd"		value="<%= Request("hidBBSAllCd")%>">
		<INPUT type="hidden" name="hidProcid"       value="<%= apstrtProcid%>">
	    <INPUT type="hidden" name="hidSessionID"    value="<%= apstrtSessionId%>">
	    <INPUT type="hidden" name="hidSysDate"     value="<%= apstrSysDate%>">
		
		</form>
	</TD>
</TR>
<%'******** 未回答・回答待ち件数表示 ********%>
<%If CInt(Session("ComType")) <> CInt(CON_ASPIT) Then%>
<TR>
	<TD style="text-align:center">
		<TABLE cellspacing="0" cellpadding="0" border="1" width="600px" height="30px" align="center">
		<TR>
			<TD>
				&nbsp;
				<img src="../Image/mark/arrow_red.gif" style="margin-bottom:-3px;" WIDTH="18" HEIGHT="16">
				未回答：<%= apintAmountUnanswer%>件&nbsp;&nbsp;
				<img src="../Image/mark/arrow_yellow.gif" style="margin-bottom:-3px;" WIDTH="18" HEIGHT="16">
				回答待ち：<%= apintAmountWait%>件&nbsp;&nbsp;
				(<%= Format(Now(),"yyyy/mm/dd")%>時点での未回答・回答待ち件数)
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%End If%>
</TABLE>

<%'******** 『投稿』フォーム(一覧に戻ったときの初期表示用に検索条件を渡す) ********%>
<FORM name="frmToukou" action="toukou.asp?hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" target="_parent">
	<INPUT type="hidden" name="hidSrcKeyWord"          value="<%= apstrKeyword%>">
	<INPUT type="hidden" name="hidSrcKeyWordRdoAnd"    value="<%= apintKeywordRdoAnd%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkTitle"  value="<%If apblnKeywordChkTitle Then Response.Write("on") End If%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkNaiyou" value="<%If apblnKeywordChkNaiyou Then Response.Write("on") End If%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkToukou" value="<%If apblnKeywordChkToukou Then Response.Write("on") End If%>">
	<INPUT type="hidden" name="hidSrcFromYear"         value="<%= apintFromYear%>">
	<INPUT type="hidden" name="hidSrcFromMonth"        value="<%= apintFromMonth%>">
	<INPUT type="hidden" name="hidSrcFromDay"          value="<%= apintFromDay%>">
	<INPUT type="hidden" name="hidSrcToYear"           value="<%= apintToYear%>">
	<INPUT type="hidden" name="hidSrcToMonth"          value="<%= apintToMonth%>">
	<INPUT type="hidden" name="hidSrcToDay"            value="<%= apintToDay%>">
	<INPUT type="hidden" name="hidSrcChkImportant"     value="<%If apblnSearchChkImportant Then Response.Write("on") End If%>%>">
	<INPUT type="hidden" name="hidSrcChkFile"          value="<%If apblnSearchChkFile Then Response.Write("on") End If%>%>">
	<INPUT type="hidden" name="hidSrcChkUnread"        value="<%If apblnSearchChkUnread Then Response.Write("on") End If%>%>">
	<INPUT type="hidden" name="hidSrcChkUnanswer"      value="<%If apblnSearchChkUnanswer Then Response.Write("on") End If%>%>">
	<INPUT type="hidden" name="hidSrcChkWait"          value="<%If apblnSearchChkWait Then Response.Write("on") End If%>%>">
	<INPUT type="hidden" name="hidSrcPrevSqlWhere"     value="<%= apstrPrevSqlWhere%>">
	<INPUT type="hidden" name="hidProcid"              value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionId%>">
	<INPUT type="hidden" name="hidSysDate"             value="<%= apstrSysDate%>">
	
</FORM>

</BODY>
</HTML>
<%
End Sub
%>

<%
Sub asMessageHTML()
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
function GotoKekka()
{
	top.location.href = "kekka.asp?resultCd=<% = apintMsgCd %>";
}
-->
</SCRIPT>
<BODY OnLoad="GotoKekka();">
</BODY>
</HTML>
<%
End Sub
%>