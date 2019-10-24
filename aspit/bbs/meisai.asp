<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: meisai.asp
'*  版数		: 001
'*  機能概要	: 一覧画面を表示
'*  備考		:
'*  更新履歴	: 2009/08/31   Rev 9.8.31 新規作成 by 鈴木
'*              : 2011/01/26   Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*              : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*              : Rev 15.2.16  ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'*              : Rev 15.8.7   レスポンス対応(select * ⇒ 項目記載へ)  by tamura
'************************************************************************
%>
<%
	'■ 定数宣言
	'明細表示設定
	Const P_CON_MAX_WIDTH             = 776		'最大表示横幅
	Const P_CON_DISPLAY_WIDTH         = 760		'表示横幅
	Const P_CON_MAX_INDENT_RANK       = 5		'最大インデント階層数
	Const P_CON_TITLE_DROP_LENGTH     = 48		'投稿ﾀｲﾄﾙ省略開始Length
	'背景色
	Const P_CON_BGCOLOR_HEADER        = "ffcc00"	'ヘッダ背景色
	Const P_CON_BGCOLOR_ODD           = "ffe4b5"	'奇数行背景色
	Const P_CON_BGCOLOR_EVEN          = "fafad2"	'偶数行背景色
	'掲示板データ列
	Const P_CON_ROW_KJ_TOUKOU_NO      = 0		'投稿番号
	Const P_CON_ROW_KJ_TITLE          = 1		'ﾀｲﾄﾙ
	Const P_CON_ROW_KJ_TOUKOU_NM      = 2		'投稿者名称
	Const P_CON_ROW_KJ_UPDDATE        = 3		'更新日時
	Const P_CON_ROW_KJ_FLG_IMPRT      = 4		'重要ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_TEMP       = 5		'添付ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_WAIT       = 6		'回答待ちﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_UNANS      = 7		'未回答ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_SELFPOST   = 8		'自投稿ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_READ       = 9		'既読ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_NUM_MUSANS     = 10	    '要回答での投稿件数
	Const P_CON_ROW_KJ_NUM_ANS        = 11	    '被回答件数
	Const P_CON_ROW_KJ_FLG_EXISTANS   = 12	    '表示対象回答存在ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_UPD_RED    = 13	    '更新日付赤字ﾌﾗｸﾞ
	'回答データ列
	Const P_CON_ROW_KT_TOUKOU_NO      = 0		'投稿番号
	Const P_CON_ROW_KT_SEQ_NO         = 1		'連番
	Const P_CON_ROW_KT_RANK_CD        = 2		'階層CD
	Const P_CON_ROW_KT_TITLE          = 3		'ﾀｲﾄﾙ
	Const P_CON_ROW_KT_TOUKOU_NM      = 4		'回答者名称
	Const P_CON_ROW_KT_UPDDATE        = 5		'更新日時
	Const P_CON_ROW_KT_FLG_UPD_RED    = 6		'更新日付赤字ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_IMPRT      = 7		'重要ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_TEMP       = 8		'添付ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_MSTANS     = 9		'要回答ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_ANSWERED   = 10	    '回答済ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_SELFPOST   = 11	    '自回答ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_OTHREPOST  = 12	    '被回答ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_READ       = 13	    '既読ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_TREE_EXIST = 14	    '表示制御対象存在ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_TREE_SEQNO = 15	    '表示制御対象連番
	
	'■ 変数宣言
	Dim apintMsgCd		'メッセージ表示変数
	Dim apstrSqlWhere	'今回実行SQL文の抽出条件
	Dim apstrToukouCdCsv'表示投稿番号のCSV
	'表示切替フラグ
	Dim apintDispMode	'表示モード
						'  1:初期表示   ⇒ 前回検索条件での抽出を行う
						'  2:通常検索   ⇒ 指定条件での検索を行う(前回条件利用も指定可)
						'  3:ページ移動 ⇒ 指定検索条件文、ページ番号を元に検索
	Dim apstrSysDate	'ワーク操作用作成日時
	Dim apstrtProcid		'PGIDを設定
	Dim apstrtSessionId		'SessionIdを設定
	'明細データ保持変数
	Dim apintKjCntAll		'抽出対象の掲示板数
	Dim apintKjCnt			'表示対象の掲示板数
	Dim aparrKjData()		'表示対象の投稿別掲示板データ
	Dim apintKtCnt			'表示対象の回答数
	Dim aparrKtData()		'表示対象の回答データ
	'ページ遷移関連
	Dim apintPageCurrent	'現在のページ数
	Dim apintPageTotal		'総ページ数
	Dim apintDispNum		'1ページの表示投稿数
	Dim apblnShowPrev		'前ページリンク表示フラグ
	Dim apblnShowNext		'次ページリンク表示フラグ
	Dim apintLoopStartIdx	'投稿番号ループ開始インデックス
	Dim apintLoopEndIdx		'投稿番号ループ終了インデックス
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

    // 検索条件を条件入力フォームに送る
    function afSendSqlWhere(vSql) {
        // 入力検索条件
        parent.fraKensaku.frmToukou.hidSrcKeyWord.value = '<%= Request("txtKeyword")%>'
        parent.fraKensaku.frmToukou.hidSrcKeyWordRdoAnd.value = '<%= Request("hidKeywordAnd")%>'
        parent.fraKensaku.frmToukou.hidSrcKeyWordChkTitle.value = '<%= Request("chkKeywordTitle")%>'
        parent.fraKensaku.frmToukou.hidSrcKeyWordChkNaiyou.value = '<%= Request("chkKeywordNaiyou")%>'
        parent.fraKensaku.frmToukou.hidSrcKeyWordChkToukou.value = '<%= Request("chkKeywordToukou")%>'
        parent.fraKensaku.frmToukou.hidSrcFromYear.value = '<%= Request("selFromYear")%>'
        parent.fraKensaku.frmToukou.hidSrcFromMonth.value = '<%= Request("selFromMonth")%>'
        parent.fraKensaku.frmToukou.hidSrcFromDay.value = '<%= Request("selFromDay")%>'
        parent.fraKensaku.frmToukou.hidSrcToYear.value = '<%= Request("selToYear")%>'
        parent.fraKensaku.frmToukou.hidSrcToMonth.value = '<%= Request("selToMonth")%>'
        parent.fraKensaku.frmToukou.hidSrcToDay.value = '<%= Request("selToDay")%>'
        parent.fraKensaku.frmToukou.hidSrcChkImportant.value = '<%= Request("chkSearchImportant")%>'
        parent.fraKensaku.frmToukou.hidSrcChkFile.value = '<%= Request("chkSearchFile")%>'
        parent.fraKensaku.frmToukou.hidSrcChkUnread.value = '<%= Request("chkSearchUnread")%>'
        parent.fraKensaku.frmToukou.hidSrcChkUnanswer.value = '<%= Request("chkSearchUnanswer")%>'
        parent.fraKensaku.frmToukou.hidSrcChkWait.value = '<%= Request("chkSearchWait")%>'
        // SQL文
        parent.fraKensaku.frmKensaku.hidPrevSqlWhere.value = vSql;
        parent.fraKensaku.frmToukou.hidSrcPrevSqlWhere.value = vSql;
    }

    // 投稿以下ツリーの開閉
    function afTreeChangeToukou(vstrToukouCd, vobjBtn) {
        // 表示切替処理対象のDIV取得
        var xobjDiv = document.getElementById('divTreeToukou' + vstrToukouCd)

        // DIV存在チェック
        if (xobjDiv == undefined) {
            return;
        }

        // 表示切替処理を実行
        if (xobjDiv.style.display == 'none') {
            // 非表示 ⇒ 表示

            xobjDiv.style.display = 'block'
            vobjBtn.src = '../image/mark/tree_open.gif'
        } else {
            // 表示 ⇒ 非表示
            xobjDiv.style.display = 'none'
            vobjBtn.src = '../image/mark/tree_close.gif'
        }

    }

    // 回答以下ツリーの開閉
    function afTreeChangeKaitou(vstrToukouCd, vstrSeqNo, vobjBtn) {
        // 表示切替処理対象のDIV取得
        var xobjDiv = document.getElementById('divTreeKaitou' + vstrToukouCd + '_' + vstrSeqNo)

        // DIV存在チェック
        if (xobjDiv == undefined) {
            return;
        }

        // 表示切替処理を実行
        if (xobjDiv.style.display == 'none') {
            // 非表示 ⇒ 表示
            xobjDiv.style.display = 'block'
            vobjBtn.src = '../image/mark/tree_open.gif'
        } else {
            // 表示 ⇒ 非表示
            xobjDiv.style.display = 'none'
            vobjBtn.src = '../image/mark/tree_close.gif'
        }

    }

-->
</SCRIPT>
</HEAD>

<%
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
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'◆ 引継値を取得
	'表示モードフラグ
	apintDispMode = 1
	If Request("hidDispMode") <> "" Then
		apintDispMode = CInt(Request("hidDispMode"))
	End If
	apintDispNum = Request("selDispNum")		'１ページの投稿表示数
	apstrtProcid	 = Request("hidProcid")			'PGIDを取得
	apstrtSessionId	 = Request("hidSessionID")		'SessionIDを取得
	apstrSysDate     = Request("hidSysDate")
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("meisai.asp", "asMain", apstrtProcid)
		'エラーメッセージ表示
		apintMsgCd = 99
		Call asDisplayMsg
		Exit Sub
	End If
	
	'◆ 表示リストの検索
	If Not afGetListData() Then
		'DB接続解除
		Call cfCloseDatabase
		'メッセージ表示
		Call asDisplayMsg
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>


<%
Function afGetListData()
'************************************************************************
'*  関数名　　: Sub afGetListData() 
'*  版数　　　: 001
'*  機能概要　: 表示対象データリスト取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*            : 2011/01/26 Rev 11.1.26 ﾎﾟｰﾀﾙからの遷移時は選択したﾃﾞｰﾀのみ表示  by 神田
'*            : Rev 15.8.7 レスポンス対応(select * ⇒ 項目記載へ)  by tamura
'************************************************************************
	Dim xIdx				'ループカウンタ
	Dim xintUserKbn			'利用者区分
	Dim xintPgKbn			'プログラム区分(1:掲示板、2:社内情報交換)
	Dim xSql				'SQL文
	Dim xSqlWhere			'SQL文のWHERE条件
	Dim xblnFlgJoin			'検索条件:条件連結ﾌﾗｸﾞ
	Dim xstrDispToukouCSV	'表示対象投稿番号のCSV
	Dim xintTempCnt			'抽出対象投稿番号件数
	Dim xarrTempData()		'抽出対象投稿番号ﾃﾞｰﾀ
	Dim xArrayPortal		'ﾎﾟｰﾀﾙ引継投稿番号
	
	afGetListData = False
	
	'利用者区分設定を取得
	Select Case CInt(Session("ComType"))
		Case 1
			xintUserKbn = 1
		Case 2
			xintUserKbn = 2
		Case 3,4
			xintUserKbn = 3
		Case 6
			xintUserKbn = 6
	End Select
	
	'プログラム区分を設定
	If (apstrtProcid = "bbs") Then
		xintPgKbn = 1
	Else
		xintPgKbn = 2
	End If
	
	'%%%%%%%%%%% ① 表示対象投稿番号の一覧を取得 %%%%%%%%%%%
	If Cstr(Request("hidBBSAllCd")) <> "" Then
		'☆☆ ﾎﾟｰﾀﾙから遷移時は、表示対象投稿番号は引数で。 ☆☆
		xArrayPortal = Split(Cstr(Request("hidBBSAllCd")),",")
		For xIdx = 0 To Ubound(xArrayPortal)
			ReDim Preserve xarrTempData(0,xIdx)
			xarrTempData(0,xIdx) = xArrayPortal(xIdx)
		Next
		'抽出総件数を保持
		xintTempCnt   = Ubound(xArrayPortal) + 1
		apintKjCntAll = xintTempCnt
	Else
		'☆☆ 通常検索時 ☆☆
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       MP_掲示板新規.投稿番号"
		'**********************↓ FROM句 ↓**********************
		If xintUserKbn = 1 Then
			'☆ASPIT管理者の場合、全データを閲覧可能
			xSql = xSql & "  FROM MP_掲示板新規"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MP_掲示板回答"
			xSql = xSql & "    ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		Else
			'☆ASPIT管理者以外の場合
			xSql = xSql & "  FROM ("		'▽▽▽ 自投稿データ
            xSql = xSql & "       SELECT MP_掲示板新規.投稿番号 "
            xSql = xSql & "             ,MP_掲示板新規.掲示板種類 "
            xSql = xSql & "             ,MP_掲示板新規.対象企業CD "
            xSql = xSql & "             ,MP_掲示板新規.企業区分 "
            xSql = xSql & "             ,MP_掲示板新規.企業CD "
            xSql = xSql & "             ,MP_掲示板新規.店舗CD "
            xSql = xSql & "             ,MP_掲示板新規.投稿者名称 "
            xSql = xSql & "             ,MP_掲示板新規.投稿日 "
            xSql = xSql & "             ,MP_掲示板新規.ﾀｲﾄﾙ "
            xSql = xSql & "             ,MP_掲示板新規.回答期限日 "
            xSql = xSql & "             ,MP_掲示板新規.内容 "
            xSql = xSql & "             ,MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1 "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1K "
            xSql = xSql & "             ,MP_掲示板新規.閲覧ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.要回答ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.重要ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間開始日 "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間終了日 "
            xSql = xSql & "             ,MP_掲示板新規.添付ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.投稿先件数 "
            xSql = xSql & "             ,MP_掲示板新規.更新日付 "
			xSql = xSql & "             , 1 AS 自投稿ﾌﾗｸﾞ"
			xSql = xSql & "          FROM MP_掲示板新規"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_掲示板投稿先"
			xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "         WHERE MP_掲示板新規.企業区分 = " & xintUserKbn
			xSql = xSql & "           AND MP_掲示板新規.企業CD   = " & Session("ComCd")
			xSql = xSql & "           AND MP_掲示板新規.店舗CD   = " & Session("BrcCd")
			xSql = xSql & "         UNION "	'▽▽▽ 自分あて投稿データ
            xSql = xSql & "       SELECT MP_掲示板新規.投稿番号 "
            xSql = xSql & "             ,MP_掲示板新規.掲示板種類 "
            xSql = xSql & "             ,MP_掲示板新規.対象企業CD "
            xSql = xSql & "             ,MP_掲示板新規.企業区分 "
            xSql = xSql & "             ,MP_掲示板新規.企業CD "
            xSql = xSql & "             ,MP_掲示板新規.店舗CD "
            xSql = xSql & "             ,MP_掲示板新規.投稿者名称 "
            xSql = xSql & "             ,MP_掲示板新規.投稿日 "
            xSql = xSql & "             ,MP_掲示板新規.ﾀｲﾄﾙ "
            xSql = xSql & "             ,MP_掲示板新規.回答期限日 "
            xSql = xSql & "             ,MP_掲示板新規.内容 "
            xSql = xSql & "             ,MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1 "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1K "
            xSql = xSql & "             ,MP_掲示板新規.閲覧ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.要回答ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.重要ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間開始日 "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間終了日 "
            xSql = xSql & "             ,MP_掲示板新規.添付ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.投稿先件数 "
            xSql = xSql & "             ,MP_掲示板新規.更新日付 "
			xSql = xSql & "             , 0 AS 自投稿ﾌﾗｸﾞ"
			xSql = xSql & "          FROM MP_掲示板新規"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_掲示板投稿先"
			xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "         WHERE M_掲示板投稿先.投稿先企業区分 = " & xintUserKbn
			xSql = xSql & "           AND M_掲示板投稿先.投稿先企業CD   = " & Session("ComCd")
			xSql = xSql & "           AND M_掲示板投稿先.投稿先店舗CD   = " & Session("BrcCd")
			xSql = xSql & "         UNION "	'▽▽▽ 自分あて投稿データ(ALL店舗投稿)
            xSql = xSql & "       SELECT MP_掲示板新規.投稿番号 "
            xSql = xSql & "             ,MP_掲示板新規.掲示板種類 "
            xSql = xSql & "             ,MP_掲示板新規.対象企業CD "
            xSql = xSql & "             ,MP_掲示板新規.企業区分 "
            xSql = xSql & "             ,MP_掲示板新規.企業CD "
            xSql = xSql & "             ,MP_掲示板新規.店舗CD "
            xSql = xSql & "             ,MP_掲示板新規.投稿者名称 "
            xSql = xSql & "             ,MP_掲示板新規.投稿日 "
            xSql = xSql & "             ,MP_掲示板新規.ﾀｲﾄﾙ "
            xSql = xSql & "             ,MP_掲示板新規.回答期限日 "
            xSql = xSql & "             ,MP_掲示板新規.内容 "
            xSql = xSql & "             ,MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1 "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1K "
            xSql = xSql & "             ,MP_掲示板新規.閲覧ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.要回答ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.重要ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間開始日 "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間終了日 "
            xSql = xSql & "             ,MP_掲示板新規.添付ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.投稿先件数 "
            xSql = xSql & "             ,MP_掲示板新規.更新日付 "
			xSql = xSql & "             , 0 AS 自投稿ﾌﾗｸﾞ"
			xSql = xSql & "          FROM MP_掲示板新規"
			xSql = xSql & "         INNER JOIN"
			'                             ↓投稿元が自分と関連のある投稿データのうち、企業のみ指定での投稿分
			xSql = xSql & "               (SELECT MP_掲示板新規.投稿番号"
			xSql = xSql & "                  FROM MP_掲示板新規"
			xSql = xSql & "                 INNER JOIN"
			xSql = xSql & "                       ("
			xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
			                                                   , Session("ComCd") _
			                                                   , Session("BrcCd") _
			                                                   , xintPgKbn _
			                                                   , 0)
			xSql = xSql & "                       ) AS TBL_取引先"
			xSql = xSql & "                    ON MP_掲示板新規.企業区分 = TBL_取引先.企業区分"
			xSql = xSql & "                   AND MP_掲示板新規.企業CD   = TBL_取引先.企業CD"
			xSql = xSql & "                   AND MP_掲示板新規.店舗CD   = TBL_取引先.店舗CD"
			xSql = xSql & "                  LEFT JOIN"
			xSql = xSql & "                       M_掲示板投稿先"
			xSql = xSql & "                    ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "                 WHERE M_掲示板投稿先.投稿先企業区分 = " & xintUserKbn
			xSql = xSql & "                   AND M_掲示板投稿先.投稿先企業CD   = " & Session("ComCd")
			xSql = xSql & "                   AND M_掲示板投稿先.投稿先店舗CD   = 99999"
			xSql = xSql & "               ) M_掲示板投稿先"
			xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "         UNION "	'▽▽▽ 自分あて投稿データ(ALL企業投稿)
            xSql = xSql & "       SELECT MP_掲示板新規.投稿番号 "
            xSql = xSql & "             ,MP_掲示板新規.掲示板種類 "
            xSql = xSql & "             ,MP_掲示板新規.対象企業CD "
            xSql = xSql & "             ,MP_掲示板新規.企業区分 "
            xSql = xSql & "             ,MP_掲示板新規.企業CD "
            xSql = xSql & "             ,MP_掲示板新規.店舗CD "
            xSql = xSql & "             ,MP_掲示板新規.投稿者名称 "
            xSql = xSql & "             ,MP_掲示板新規.投稿日 "
            xSql = xSql & "             ,MP_掲示板新規.ﾀｲﾄﾙ "
            xSql = xSql & "             ,MP_掲示板新規.回答期限日 "
            xSql = xSql & "             ,MP_掲示板新規.内容 "
            xSql = xSql & "             ,MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1 "
            xSql = xSql & "             ,MP_掲示板新規.ﾌｧｲﾙ名1K "
            xSql = xSql & "             ,MP_掲示板新規.閲覧ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.要回答ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.重要ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間開始日 "
            xSql = xSql & "             ,MP_掲示板新規.掲載期間終了日 "
            xSql = xSql & "             ,MP_掲示板新規.添付ﾌﾗｸﾞ "
            xSql = xSql & "             ,MP_掲示板新規.投稿先件数 "
            xSql = xSql & "             ,MP_掲示板新規.更新日付 "
			xSql = xSql & "             , 0 AS 自投稿ﾌﾗｸﾞ"
			xSql = xSql & "          FROM MP_掲示板新規"
			xSql = xSql & "         INNER JOIN"
			'                             ↓投稿元が自分と関連のある投稿データのうち、『全て』での投稿分
			xSql = xSql & "               (SELECT MP_掲示板新規.投稿番号"
			xSql = xSql & "                  FROM MP_掲示板新規"
			xSql = xSql & "                 INNER JOIN"
			xSql = xSql & "                       ("
			xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
			                                                   , Session("ComCd") _
			                                                   , Session("BrcCd") _
			                                                   , xintPgKbn _
			                                                   , 0)
			xSql = xSql & "                       ) AS TBL_取引先"
			xSql = xSql & "                    ON MP_掲示板新規.企業区分 = TBL_取引先.企業区分"
			xSql = xSql & "                   AND MP_掲示板新規.企業CD   = TBL_取引先.企業CD"
			xSql = xSql & "                   AND MP_掲示板新規.店舗CD   = TBL_取引先.店舗CD"
			xSql = xSql & "                  LEFT JOIN"
			xSql = xSql & "                       M_掲示板投稿先"
			xSql = xSql & "                    ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "                 WHERE M_掲示板投稿先.投稿先企業区分 = " & xintUserKbn
			xSql = xSql & "                   AND M_掲示板投稿先.投稿先企業CD = 999999999"
			xSql = xSql & "                   AND M_掲示板投稿先.投稿先店舗CD = 99999"
			xSql = xSql & "               ) M_掲示板投稿先"
			xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
			xSql = xSql & "       ) AS MP_掲示板新規"
			xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT MP_掲示板回答.投稿番号 "
            xSql = xSql & "              ,MP_掲示板回答.連番 "
            xSql = xSql & "              ,MP_掲示板回答.回答元企業区分 "
            xSql = xSql & "              ,MP_掲示板回答.回答元企業CD "
            xSql = xSql & "              ,MP_掲示板回答.回答元店舗CD "
            xSql = xSql & "              ,MP_掲示板回答.回答先企業区分 "
            xSql = xSql & "              ,MP_掲示板回答.回答先企業CD "
            xSql = xSql & "              ,MP_掲示板回答.回答先店舗CD "
            xSql = xSql & "              ,MP_掲示板回答.回答者名称 "
            xSql = xSql & "              ,MP_掲示板回答.回答日 "
            xSql = xSql & "              ,MP_掲示板回答.ﾀｲﾄﾙ "
            xSql = xSql & "              ,MP_掲示板回答.内容 "
            xSql = xSql & "              ,MP_掲示板回答.回答対象連番 "
            xSql = xSql & "              ,MP_掲示板回答.回答親連番 "
            xSql = xSql & "              ,MP_掲示板回答.階層CD "
            xSql = xSql & "              ,MP_掲示板回答.要回答ﾌﾗｸﾞ "
            xSql = xSql & "              ,MP_掲示板回答.重要ﾌﾗｸﾞ "
            xSql = xSql & "              ,MP_掲示板回答.添付ﾌﾗｸﾞ "
            xSql = xSql & "              ,MP_掲示板回答.添付ﾌｧｲﾙ "
            xSql = xSql & "              ,MP_掲示板回答.ﾌｧｲﾙ名 "
            xSql = xSql & "              ,MP_掲示板回答.回答ﾌﾗｸﾞ "
            xSql = xSql & "              ,MP_掲示板回答.更新日付 "
			xSql = xSql & "          FROM MP_掲示板新規"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               MP_掲示板回答"
			xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
			xSql = xSql & "         WHERE (   MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
			xSql = xSql & "                OR (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
			xSql = xSql & "                    AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
			xSql = xSql & "                    AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
			xSql = xSql & "                   )"
			xSql = xSql & "                OR (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
			xSql = xSql & "                    AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
			xSql = xSql & "                    AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
			xSql = xSql & "                   )"
			xSql = xSql & "               )"
			xSql = xSql & "       ) AS MP_掲示板回答"
			xSql = xSql & "    ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		End If
		'                ↓↓↓ 検索条件用JOIN ↓↓↓
		'○ 重要ﾁｪｯｸ用JOIN
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 重要ﾌﾗｸﾞがたっている投稿が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "         WHERE MP_掲示板新規.重要ﾌﾗｸﾞ = 1"
		xSql = xSql & "       ) AS TBL_重要投稿"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_重要投稿.投稿番号"
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 重要ﾌﾗｸﾞがたっている回答が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               MP_掲示板回答"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		xSql = xSql & "         WHERE (   MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
		xSql = xSql & "                OR (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "                OR (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "               )"
		xSql = xSql & "           AND MP_掲示板回答.重要ﾌﾗｸﾞ <> 0"
		xSql = xSql & "       ) AS TBL_重要回答"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_重要回答.投稿番号"
		'○ 添付ﾁｪｯｸ用JOIN
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 添付ﾌﾗｸﾞがたっている投稿が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "         WHERE MP_掲示板新規.添付ﾌﾗｸﾞ <> 0"
		xSql = xSql & "       ) AS TBL_添付投稿"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_添付投稿.投稿番号"
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 添付ﾌﾗｸﾞがたっている回答が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               MP_掲示板回答"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		xSql = xSql & "         WHERE (   MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
		xSql = xSql & "                OR (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "                OR (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "               )"
		xSql = xSql & "           AND MP_掲示板回答.添付ﾌﾗｸﾞ <> 0"
		xSql = xSql & "       ) AS TBL_添付回答"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_添付回答.投稿番号"
		'○ 未読ﾁｪｯｸ用JOIN
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 被投稿かつ既読ﾌﾗｸﾞがたっていない投稿が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT DISTINCT"
		xSql = xSql & "                       投稿番号"
		xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "                 WHERE M_掲示板ｽﾃｰﾀｽ.連番 = 0"
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintUserKbn
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.既読ﾌﾗｸﾞ       = 1"
		xSql = xSql & "               ) TBL_既読投稿"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号     = TBL_既読投稿.投稿番号"
		xSql = xSql & "         WHERE (   MP_掲示板新規.企業区分 <> " & xintUserKbn
		xSql = xSql & "                OR MP_掲示板新規.企業CD   <> " & Session("ComCd")
		xSql = xSql & "                OR MP_掲示板新規.店舗CD   <> " & Session("BrcCd")
		xSql = xSql & "               )"
		xSql = xSql & "           AND TBL_既読投稿.投稿番号 Is Null"
		xSql = xSql & "       ) AS TBL_未読投稿"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_未読投稿.投稿番号"
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 被回答かつ既読ﾌﾗｸﾞがたっていない回答が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板回答.投稿番号"
		xSql = xSql & "          FROM MP_掲示板回答"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT DISTINCT"
		xSql = xSql & "                       投稿番号"
		xSql = xSql & "                     , 連番"
		xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "                 WHERE M_掲示板ｽﾃｰﾀｽ.連番 <> 0"
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintUserKbn
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.既読ﾌﾗｸﾞ       = 1"
		xSql = xSql & "               ) TBL_既読回答"
		xSql = xSql & "            ON MP_掲示板回答.投稿番号       = TBL_既読回答.投稿番号"
		xSql = xSql & "           AND MP_掲示板回答.連番           = TBL_既読回答.連番"
		xSql = xSql & "         WHERE TBL_既読回答.投稿番号 Is Null"
		xSql = xSql & "           AND MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "           AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "           AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "       ) AS TBL_未読回答"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_未読回答.投稿番号"
		'○ 未回答ﾁｪｯｸ用JOIN
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 被投稿かつ要回答かつ回答ﾌﾗｸﾞがたっていない投稿が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT DISTINCT 投稿番号"
		xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "                 WHERE M_掲示板ｽﾃｰﾀｽ.連番 = 0"
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintUserKbn
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ       = 1"
		xSql = xSql & "               ) TBL_回答済投稿"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号     = TBL_回答済投稿.投稿番号"
		xSql = xSql & "         WHERE (   MP_掲示板新規.企業区分 <> " & xintUserKbn
		xSql = xSql & "                OR MP_掲示板新規.企業CD   <> " & Session("ComCd")
		xSql = xSql & "                OR MP_掲示板新規.店舗CD   <> " & Session("BrcCd")
		xSql = xSql & "               )"
		xSql = xSql & "           AND MP_掲示板新規.要回答ﾌﾗｸﾞ   = 1"
		xSql = xSql & "           AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
		xSql = xSql & "           AND TBL_回答済投稿.投稿番号 Is Null"
		xSql = xSql & "       ) AS TBL_未回答投稿"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_未回答投稿.投稿番号"
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 被回答かつ要回答かつ回答ﾌﾗｸﾞがたっていない回答が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               MP_掲示板回答"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		xSql = xSql & "         WHERE Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
		xSql = xSql & "           AND MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "           AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "           AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           AND MP_掲示板回答.要回答ﾌﾗｸﾞ     = 1"
		xSql = xSql & "           AND MP_掲示板回答.回答ﾌﾗｸﾞ       = 0"
		xSql = xSql & "       ) AS TBL_未回答回答"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_未回答回答.投稿番号"
		'○ 回答待ちﾁｪｯｸ用JOIN
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 自投稿かつ要回答かつ回答ﾌﾗｸﾞがたっていない投稿が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT DISTINCT 投稿番号"
		xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "                 WHERE M_掲示板ｽﾃｰﾀｽ.連番     = 0"
		xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0"
		xSql = xSql & "               ) TBL_未回答存在投稿"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号     = TBL_未回答存在投稿.投稿番号"
		xSql = xSql & "         WHERE MP_掲示板新規.企業区分     = " & xintUserKbn
		xSql = xSql & "           AND MP_掲示板新規.企業CD       = " & Session("ComCd")
		xSql = xSql & "           AND MP_掲示板新規.店舗CD       = " & Session("BrcCd")
		xSql = xSql & "           AND MP_掲示板新規.要回答ﾌﾗｸﾞ   = 1"
		xSql = xSql & "           AND Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
		xSql = xSql & "           AND TBL_未回答存在投稿.投稿番号 Is Not Null"
		xSql = xSql & "       ) AS TBL_回答待ち投稿"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_回答待ち投稿.投稿番号"
		xSql = xSql & "  LEFT JOIN"	'▽▽▽ 自回答かつ要回答かつ回答ﾌﾗｸﾞがたっていない回答が存在する投稿番号
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               MP_掲示板新規.投稿番号"
		xSql = xSql & "          FROM MP_掲示板新規"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               MP_掲示板回答"
		xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
		xSql = xSql & "         WHERE Convert(Varchar, IsNull(MP_掲示板新規.回答期限日,GetDate()), 111) >= Convert(Varchar, GetDate(), 111)"
		xSql = xSql & "           AND MP_掲示板回答.回答元企業区分 = " & xintUserKbn
		xSql = xSql & "           AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "           AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           AND MP_掲示板回答.要回答ﾌﾗｸﾞ     = 1"
		xSql = xSql & "           AND MP_掲示板回答.回答ﾌﾗｸﾞ       = 0"
		xSql = xSql & "       ) AS TBL_回答待ち回答"
		xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_回答待ち回答.投稿番号"
		'**********************↓ WHERE句 ↓**********************
		If (apstrtProcid = "bbs") Then
			'掲示板の場合
			xSql = xSql & " WHERE MP_掲示板新規.掲示板種類 = 9 "
		Else
			'社内情報交換の場合
			xSql = xSql & " WHERE MP_掲示板新規.掲示板種類 = 99 "
		End If
		'表示モード別に検索条件SQLの設定
		xSqlWhere = ""
		Select Case apintDispMode
			Case 1	'☆初期表示の場合
				If Request("hidPrevSqlWhere") = "" Then
					'検索画面が初表示の場合
					xSqlWhere = xSqlWhere & " AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(),"yyyy/mm/dd") & "'"
					xSqlWhere = xSqlWhere & " AND MP_掲示板新規.掲載期間終了日 >= '" & Format(Now(),"yyyy/mm/dd") & "'"
				Else
					'以前に検索を行っている場合
					xSqlWhere = Replace(Request("hidPrevSqlWhere"), "\", "")
				End If
				
			Case 2	'☆通常検索の場合
				'○ キーワード -- 入力がある and タイトル・内容・投稿者のいずれかにチェックがある場合
				If (Trim(Request("txtKeyword")) <> "") And (Request("chkKeywordTitle") = "on" Or Request("chkKeywordNaiyou") = "on" Or Request("chkKeywordToukou") = "on") Then
					Dim xstrKeyWordTemp
					Dim xarrKeyWord
					Dim xblnFlgKeywordJoin
					Dim xstrKeywordJoin
					'複数キーワード時の連結条件を設定
					If Request("hidKeywordAnd") = "1" Then
						xstrKeywordJoin = " OR "
					Else
						xstrKeywordJoin = " AND "
					End If
					'半角・全角スペースで区切られたキーワードを配列化
					xstrKeyWordTemp = Replace(Request("txtKeyword"), " ", "'")	'半角ｽﾍﾟｰｽ ⇒ ,
					xstrKeyWordTemp = Replace(xstrKeyWordTemp, "　", "'")		'全角ｽﾍﾟｰｽ ⇒ ,
					xstrKeyWordTemp = Replace(xstrKeyWordTemp, "?", "??")		'? ⇒ ??
					xstrKeyWordTemp = Replace(xstrKeyWordTemp, "%", "?%")		'% ⇒ ?%
					xstrKeyWordTemp = Replace(xstrKeyWordTemp, "_", "?_")		'_ ⇒ ?_
					xarrKeyWord     = Split(xstrKeyWordTemp, "'")
					
					'SQL文作成開始
					xblnFlgJoin = False
					xSqlWhere = xSqlWhere & " AND ("
					'タイトル -- (チェック有の場合のみ)
					If Request("chkKeywordTitle") = "on" Then
						xblnFlgKeywordJoin = False
						xblnFlgJoin = True
						xSqlWhere = xSqlWhere & "("
						For xIdx = 0 To Ubound(xarrKeyWord)						
							If Trim(xarrKeyWord(xIdx)) <> "" Then
								'キーワードが複数の場合指定条件で連結
								If xblnFlgKeywordJoin Then
									xSqlWhere = xSqlWhere & xstrKeywordJoin
								End If
								xSqlWhere = xSqlWhere & "(   MP_掲示板新規.ﾀｲﾄﾙ Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & " OR MP_掲示板回答.ﾀｲﾄﾙ Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & ")"
								xblnFlgKeywordJoin = True
							End If
						Next
						xSqlWhere = xSqlWhere & ")"
					End If
					'内容 -- (チェック有の場合のみ)
					If Request("chkKeywordNaiyou") = "on" Then
						'複数条件指定の場合、ORで連結
						If xblnFlgJoin Then
							xSqlWhere = xSqlWhere & " OR "
						End If
						xblnFlgKeywordJoin = False
						xblnFlgJoin = True
						xSqlWhere = xSqlWhere & "("
						For xIdx = 0 To Ubound(xarrKeyWord)						
							If Trim(xarrKeyWord(xIdx)) <> "" Then
								'キーワードが複数の場合指定条件で連結
								If xblnFlgKeywordJoin Then
									xSqlWhere = xSqlWhere & xstrKeywordJoin
								End If
								xSqlWhere = xSqlWhere & "(   MP_掲示板新規.内容 Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & " OR MP_掲示板回答.内容 Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & ")"
								xblnFlgKeywordJoin = True
							End If
						Next
						xSqlWhere = xSqlWhere & ")"
					End If
					'投稿者 -- (チェック有の場合のみ)
					If Request("chkKeywordToukou") = "on" Then
						'複数条件指定の場合、ORで連結
						If xblnFlgJoin Then
							xSqlWhere = xSqlWhere & " OR "
						End If
						xblnFlgKeywordJoin = False
						xblnFlgJoin = True
						xSqlWhere = xSqlWhere & "("
						For xIdx = 0 To Ubound(xarrKeyWord)						
							If Trim(xarrKeyWord(xIdx)) <> "" Then
								'キーワードが複数の場合指定条件で連結
								If xblnFlgKeywordJoin Then
									xSqlWhere = xSqlWhere & xstrKeywordJoin
								End If
								xSqlWhere = xSqlWhere & "(   MP_掲示板新規.投稿者名称 Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & " OR MP_掲示板回答.回答者名称 Like '%" & xarrKeyWord(xIdx) & "%' ESCAPE '?' "
								xSqlWhere = xSqlWhere & ")"
								xblnFlgKeywordJoin = True
							End If
						Next
						xSqlWhere = xSqlWhere & ")"
					End If
					xSqlWhere = xSqlWhere & ")"
				End If
				'○ 掲載日From -- 入力がある場合
				If Request("selFromYear") <> "" Then
					xSqlWhere = xSqlWhere & " AND MP_掲示板新規.掲載期間終了日 >= '" & Request("selFromYear") & "/" & Right("00" & Request("selFromMonth"), 2) & "/" & Right("00" & Request("selFromDay"), 2) & "'"
				End If
				'○ 掲載日To -- 入力がある場合
				If Request("selToYear") <> "" Then
					xSqlWhere = xSqlWhere & " AND MP_掲示板新規.掲載期間開始日 <= '" & Request("selToYear") & "/" & Right("00" & Request("selToMonth"), 2) & "/" & Right("00" & Request("selToDay"), 2) & "'"
				End If
				'○ 重要・添付資料有 -- いずれかにチェックがある場合
				If (Request("chkSearchImportant") = "on") Or (Request("chkSearchFile") = "on") Then
					xblnFlgJoin = False
					xSqlWhere = xSqlWhere & " AND ("
					'重要 -- (チェック有の場合のみ)
					If (Request("chkSearchImportant") = "on") Then
						xSqlWhere = xSqlWhere & "(   TBL_重要投稿.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & " OR TBL_重要回答.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & ")"
						xblnFlgJoin = True
					End If
					'添付資料有 -- (チェック有の場合のみ)
					If (Request("chkSearchFile") = "on") Then
						If xblnFlgJoin Then
							xSqlWhere = xSqlWhere & " OR "
						End If
						xSqlWhere = xSqlWhere & "(   TBL_添付投稿.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & " OR TBL_添付回答.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & ")"
						xblnFlgJoin = True
					End If
					xSqlWhere = xSqlWhere & ")"
				End If
				'○ 未読・未回答・回答待ち -- いずれかにチェックがある場合
				If (Request("chkSearchUnread") = "on") Or (Request("chkSearchUnanswer") = "on") Or (Request("chkSearchWait") = "on") Then
					xblnFlgJoin = False
					xSqlWhere = xSqlWhere & " AND ("
					'未読 -- (チェック有の場合のみ)
					If (Request("chkSearchUnread") = "on") Then
						xSqlWhere = xSqlWhere & "(   TBL_未読投稿.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & " OR TBL_未読回答.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & ")"
						xblnFlgJoin = True
					End If
					'未回答 -- (チェック有の場合のみ)
					If (Request("chkSearchUnanswer") = "on") Then
						If xblnFlgJoin Then
							xSqlWhere = xSqlWhere & " OR "
						End If
						xSqlWhere = xSqlWhere & "(   TBL_未回答投稿.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & " OR TBL_未回答回答.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & ")"
						xblnFlgJoin = True
					End If
					'回答待ち -- (チェック有の場合のみ)
					If (Request("chkSearchWait") = "on") Then
						If xblnFlgJoin Then
							xSqlWhere = xSqlWhere & " OR "
						End If
						xSqlWhere = xSqlWhere & "(   TBL_回答待ち投稿.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & " OR TBL_回答待ち回答.投稿番号 Is Not Null"
						xSqlWhere = xSqlWhere & ")"
						xblnFlgJoin = True
					End If
					xSqlWhere = xSqlWhere & ")"
				End If
				'○ 前回の検索条件を利用 -- チェックがある場合
				If (Request("chkSearchAgain") = "on") Then
					xSqlWhere = xSqlWhere & Replace(Request("hidPrevSqlWhere"), "\", "")
				End If
				
				'検索条件が未入力の場合、全て抽出
				If Trim(xSqlWhere = "") Then
					xSqlWhere = " AND MP_掲示板新規.投稿番号 Is Not Null"
				End If
				
				'未来投稿は管理者・投稿者のみ閲覧可能
				If xintUserKbn <> 1 Then
					xSqlWhere = xSqlWhere & " AND (   MP_掲示板新規.自投稿ﾌﾗｸﾞ = 1"
					xSqlWhere = xSqlWhere & "      OR (    MP_掲示板新規.自投稿ﾌﾗｸﾞ = 0"
					xSqlWhere = xSqlWhere & "          AND MP_掲示板新規.掲載期間開始日 <= '" & Format(Now(),"yyyy/mm/dd") & "'"
					xSqlWhere = xSqlWhere & "         )"
					xSqlWhere = xSqlWhere & "     )"
				End If
				
			Case 3	'☆ページ移動の場合
				'前回の検索条件を利用
				xSqlWhere = Replace(Request("hidPrevSqlWhere"), "\", "")
				
		End Select
		'作成したWhere句を結合
		xSql = xSql & xSqlWhere
		'**********************↓ ORDER BY句 ↓**********************
		xSql = xSql & " ORDER BY "
		xSql = xSql & "       MP_掲示板新規.投稿番号 DESC"
	
		'WHERE文をJavaScriptでkensaku.aspに渡すため、シングルクォテーションのエスケープを行う
		apstrSqlWhere = Replace(xSqlWhere, "'", "\'")
	
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, False)
			Case SQL_NG
				'エラー
				apintMsgCd = 99
				Call asOutputDBErrLogBBS(Err, "meisai.asp", "afGetListData", xSql, apstrtProcid)
				Exit Function
			Case SQL_DATA_NONE
				apintMsgCd = 1
				Exit Function
		End Select
	
		'抽出総件数を保持
		apintKjCntAll = xintTempCnt
	End If
	
	'%%%%%%%%%%% ② 抽出結果からページ表示条件を求める %%%%%%%%%%%
	apintPageTotal = Fix(xintTempCnt / apintDispNum)
	If (xintTempCnt Mod apintDispNum) <> 0 Then
		apintPageTotal = apintPageTotal + 1
	End If
	'表示ページ毎の設定
	If apintDispMode <> 3 Then
		'最初のページの場合
		apintPageCurrent = 1
		apblnShowPrev    = False
		apblnShowNext    = apintPageTotal > 1
	Else
		'ページ遷移の場合
		apintPageCurrent = CInt(Request("hidMovePage"))
		apblnShowPrev    = apintPageCurrent >= 2
		apblnShowNext    = apintPageCurrent <> apintPageTotal
	End If
	'表示ページ数からループ開始と終了のインデックスを求める。
	apintLoopStartIdx = (apintDispNum * (apintPageCurrent - 1))
	apintLoopEndIdx   = ((apintDispNum * apintPageCurrent) - 1)
	If apintLoopEndIdx > (xintTempCnt - 1) Then
		apintLoopEndIdx = (xintTempCnt - 1)
	End If
	
	'%%%%%%%%%%% ③ ②のページ表示条件に応じて表示対象投稿番号を抜き出す %%%%%%%%%%%
	'前へ・次へボタン用投稿番号CSV作成(抽出対象投稿番号全て)
	apstrToukouCdCsv = ""
	For xIdx = 0 To (xintTempCnt - 1)
		If apstrToukouCdCsv <> "" Then
			apstrToukouCdCsv = apstrToukouCdCsv & ","
		End If
		apstrToukouCdCsv = apstrToukouCdCsv & xarrTempData(0, xIdx)
	Next
	'表示対象投稿番号のCSVを作成(表示対象分のみ)
	xstrDispToukouCSV = ""
	For xIdx = apintLoopStartIdx To apintLoopEndIdx
		If xstrDispToukouCSV <> "" Then
			xstrDispToukouCSV = xstrDispToukouCSV & ","
		End If
		xstrDispToukouCSV = xstrDispToukouCSV & "'" & xarrTempData(0, xIdx) & "'"
	Next
	
	'%%%%%%%%%%% ④ 表示対象投稿番号の投稿データを取得する %%%%%%%%%%%
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT MP_掲示板新規.投稿番号"
	xSql = xSql & "     , MP_掲示板新規.ﾀｲﾄﾙ"
	xSql = xSql & "     , TBL_投稿者名称.名称"
	xSql = xSql & "     , MP_掲示板新規.更新日付"
	xSql = xSql & "     , MP_掲示板新規.重要ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN MP_掲示板新規.添付ﾌﾗｸﾞ<> 0"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 添付ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_回答待ち.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 回答待ちﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_未回答.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 未回答ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板新規.企業区分 = " & xintUserKbn
	xSql = xSql & "                  AND MP_掲示板新規.企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板新規.店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 自投稿"
	xSql = xSql & "     , CASE WHEN TBL_投稿既読.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 既読ﾌﾗｸﾞ"
	xSql = xSql & "     , IsNull(TBL_要回答数.要回答数,0)"
	xSql = xSql & "     , IsNull(TBL_回答数.回答数,0)"
	xSql = xSql & "     , CASE WHEN TBL_回答存在投稿.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 回答存在ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN MP_掲示板新規.更新日付 > IsNull(TBL_回答存在投稿.最古更新日付, '2999/12/31 00:00:00')"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 更新日付赤字表示ﾌﾗｸﾞ"
	'**********************↓ FROM句 ↓**********************
	xSql = xSql & "  FROM MP_掲示板新規"
	'○ 投稿者名称取得要JOIN
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & "       (" & afGetSqlToukousyaName(0)
	xSql = xSql & "       ) AS TBL_投稿者名称"
	xSql = xSql & "    ON MP_掲示板新規.企業区分 = TBL_投稿者名称.企業区分"
	xSql = xSql & "   AND MP_掲示板新規.企業CD   = TBL_投稿者名称.企業CD"
	xSql = xSql & "   AND MP_掲示板新規.店舗CD   = TBL_投稿者名称.店舗CD"
	'○ 回答待ちﾌﾗｸﾞ取得用JOIN -- 自投稿かつ要回答かつ回答期限内の掲示板にひもつくM_掲示板ｽﾃｰﾀｽのなかに、回答ﾌﾗｸﾞ=0のデータがある場合回答待ち
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & "       (SELECT DISTINCT TBL_自投稿.投稿番号"
	xSql = xSql & "          FROM (SELECT *"
	xSql = xSql & "                  FROM MP_掲示板新規"
	xSql = xSql & "                 WHERE 企業区分 = " & xintUserKbn
	xSql = xSql & "                   AND 企業CD   = " & Session("ComCd")
	xSql = xSql & "                   AND 店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                   AND Convert(Varchar,IsNull(回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "                   AND 要回答ﾌﾗｸﾞ = 1"
	xSql = xSql & "               ) TBL_自投稿"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "            ON TBL_自投稿.投稿番号 = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "         WHERE M_掲示板ｽﾃｰﾀｽ.連番      = 0"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ  = 0"
	xSql = xSql & "       ) AS TBL_回答待ち"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_回答待ち.投稿番号"
	'○ 未回答ﾌﾗｸﾞ取得用JOIN -- 被投稿かつ要回答かつ回答期限内の掲示板にひもつくM_掲示板ｽﾃｰﾀｽの回答ﾌﾗｸﾞ=0の場合、未回答
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & "       (SELECT DISTINCT TBL_被投稿.投稿番号"
	xSql = xSql & "          FROM (SELECT *"
	xSql = xSql & "                  FROM MP_掲示板新規"
	xSql = xSql & "                 WHERE (   企業区分 <> " & xintUserKbn
	xSql = xSql & "                        OR 企業CD   <> " & Session("ComCd")
	xSql = xSql & "                        OR 店舗CD   <> " & Session("BrcCd")
	xSql = xSql & "                       )"
	xSql = xSql & "                   AND Convert(Varchar,IsNull(回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "                   AND 要回答ﾌﾗｸﾞ = 1"
	xSql = xSql & "               ) TBL_被投稿"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "            ON TBL_被投稿.投稿番号  = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "           AND TBL_被投稿.企業区分  = M_掲示板ｽﾃｰﾀｽ.投稿元企業区分"
	xSql = xSql & "           AND TBL_被投稿.企業CD    = M_掲示板ｽﾃｰﾀｽ.投稿元企業CD"
	xSql = xSql & "           AND TBL_被投稿.店舗CD    = M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD"
	xSql = xSql & "         WHERE M_掲示板ｽﾃｰﾀｽ.連番           = 0"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ       = 0"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintUserKbn
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "       ) AS TBL_未回答"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_未回答.投稿番号"
	'○ 投稿既読ﾌﾗｸﾞ用JOIN -- 掲示板にひもつく掲示板ｽﾃｰﾀｽのうち自分あてかつ既読ﾌﾗｸﾞ=1のデータがある場合、既読
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT MP_掲示板新規.投稿番号"
	xSql = xSql & "          FROM MP_掲示板新規"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "            ON MP_掲示板新規.投稿番号   = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "           AND MP_掲示板新規.企業区分   = M_掲示板ｽﾃｰﾀｽ.投稿元企業区分"
	xSql = xSql & "           AND MP_掲示板新規.企業CD     = M_掲示板ｽﾃｰﾀｽ.投稿元企業CD" 
	xSql = xSql & "           AND MP_掲示板新規.店舗CD     = M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintUserKbn
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.連番 = 0"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.既読ﾌﾗｸﾞ = 1"
	xSql = xSql & "       ) AS TBL_投稿既読"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_投稿既読.投稿番号"
	'○ 要回答数取得用JOIN -- 自投稿かつ要回答の掲示板にひもつくM_掲示板ｽﾃｰﾀｽの件数
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT MP_掲示板新規.投稿番号"
	xSql = xSql & "             , IsNull(COUNT(M_掲示板ｽﾃｰﾀｽ.投稿番号), 0) AS 要回答数"
	xSql = xSql & "          FROM MP_掲示板新規"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.連番 = 0"
	xSql = xSql & "         WHERE MP_掲示板新規.企業区分   = " & xintUserKbn
	xSql = xSql & "           AND MP_掲示板新規.企業CD     = " & Session("ComCd")
	xSql = xSql & "           AND MP_掲示板新規.店舗CD     = " & Session("BrcCd")
	xSql = xSql & "           AND MP_掲示板新規.要回答ﾌﾗｸﾞ = 1"
	xSql = xSql & "           AND Convert(Varchar,ISNULL(MP_掲示板新規.回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               MP_掲示板新規.投稿番号"
	xSql = xSql & "       ) AS TBL_要回答数"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_要回答数.投稿番号"
	'○ 回答数取得用JOIN -- 自投稿の掲示板にひもつく掲示板回答の件数
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT MP_掲示板新規.投稿番号"
	xSql = xSql & "             , COUNT(MP_掲示板回答.投稿番号) AS 回答数"
	xSql = xSql & "          FROM MP_掲示板新規"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               MP_掲示板回答"
	xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
	xSql = xSql & "           AND 回答対象連番 = 0"
	xSql = xSql & "         WHERE MP_掲示板新規.企業区分   = " & xintUserKbn
	xSql = xSql & "           AND MP_掲示板新規.企業CD     = " & Session("ComCd")
	xSql = xSql & "           AND MP_掲示板新規.店舗CD     = " & Session("BrcCd")
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               MP_掲示板新規.投稿番号"
	xSql = xSql & "       ) AS TBL_回答数"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_回答数.投稿番号"
	'○ 回答存在ﾌﾗｸﾞ用JOIN -- 掲示板にひもつく回答ﾃﾞｰﾀが存在するかしないか
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               MP_掲示板新規.投稿番号"
	xSql = xSql & "             , MIN(MP_掲示板回答.更新日付) AS 最古更新日付"
	xSql = xSql & "          FROM MP_掲示板新規"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               MP_掲示板回答"
	xSql = xSql & "            ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
	xSql = xSql & "         WHERE MP_掲示板回答.投稿番号 Is Not Null"
	If xintUserKbn <> 1 Then
		'管理者以外の場合、閲覧可能な回答のみを抽出する
		xSql = xSql & "           AND (   MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
		xSql = xSql & "                OR (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "                OR (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "                    AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "                    AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "                   )"
		xSql = xSql & "               )"
	End If
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               MP_掲示板新規.投稿番号"
	xSql = xSql & "       ) AS TBL_回答存在投稿"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_回答存在投稿.投稿番号"
	'**********************↓ WHERE句以下 ↓**********************
	xSql = xSql & " WHERE MP_掲示板新規.投稿番号 IN (" & xstrDispToukouCSV & ")"
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       MP_掲示板新規.投稿番号 desc"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKjCnt, aparrKjData, False)
		Case SQL_NG, SQL_DATA_NONE
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "meisai.asp", "afGetListData", xSql, apstrtProcid)
			Exit Function
	End Select
	
	'%%%%%%%%%%% ⑤ 表示対象投稿番号の回答データを取得する %%%%%%%%%%%
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT MP_掲示板新規.投稿番号"
	xSql = xSql & "     , MP_掲示板回答.連番"
	xSql = xSql & "     , MP_掲示板回答.階層CD"
	xSql = xSql & "     , MP_掲示板回答.ﾀｲﾄﾙ"
	xSql = xSql & "     , TBL_投稿者名称.名称"
	xSql = xSql & "     , MP_掲示板回答.更新日付"
	xSql = xSql & "     , TBL_下位階層.赤字ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板回答.重要ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板回答.添付ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN Convert(Varchar,IsNull(MP_掲示板新規.回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "            THEN MP_掲示板回答.要回答ﾌﾗｸﾞ"
	xSql = xSql & "            ELSE 0"
	xSql = xSql & "        END AS 要回答ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板回答.回答ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
	xSql = xSql & "                  AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 自回答ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
	xSql = xSql & "                  AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 被回答ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN M_掲示板ｽﾃｰﾀｽ.既読ﾌﾗｸﾞ = 1"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 既読ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_表示制御対象.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS ﾂﾘｰ制御対象存在ﾌﾗｸﾞ"
	xSql = xSql & "     , IsNull(TBL_表示制御対象.連番, 0) AS ﾂﾘｰ制御対象連番"
	xSql = xSql & "  FROM MP_掲示板新規"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MP_掲示板回答"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号       = MP_掲示板回答.投稿番号"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号       = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "   AND MP_掲示板回答.連番           = M_掲示板ｽﾃｰﾀｽ.連番"
	xSql = xSql & "   AND MP_掲示板回答.回答元企業区分 = M_掲示板ｽﾃｰﾀｽ.投稿元企業区分"
	xSql = xSql & "   AND MP_掲示板回答.回答元企業CD   = M_掲示板ｽﾃｰﾀｽ.投稿元企業CD"
	xSql = xSql & "   AND MP_掲示板回答.回答元店舗CD   = M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD"
	xSql = xSql & "   AND MP_掲示板回答.回答先企業区分 = M_掲示板ｽﾃｰﾀｽ.投稿先企業区分"
	xSql = xSql & "   AND MP_掲示板回答.回答先企業CD   = M_掲示板ｽﾃｰﾀｽ.投稿先企業CD"
	xSql = xSql & "   AND MP_掲示板回答.回答先店舗CD   = M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD"
	'○ 回答者名称取得要JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (" & afGetSqlToukousyaName(0)
	xSql = xSql & "       ) AS TBL_投稿者名称"
	xSql = xSql & "    ON MP_掲示板回答.回答元企業区分 = TBL_投稿者名称.企業区分"
	xSql = xSql & "   AND MP_掲示板回答.回答元企業CD   = TBL_投稿者名称.企業CD"
	xSql = xSql & "   AND MP_掲示板回答.回答元店舗CD   = TBL_投稿者名称.店舗CD"
	'○ 赤字ﾌﾗｸﾞ用JOIN -- 自分と同じ回答親連番で自分より階層CDが大きいデータのうちで更新日時が最も新しいものより自分の更新日時が新しい場合、更新日時を赤字で表示
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT MP_掲示板回答.投稿番号"
	xSql = xSql & "             , MP_掲示板回答.連番"
	xSql = xSql & "             , CASE WHEN MP_掲示板回答.更新日付 >= IsNull(MAX(TBL_下位階層.更新日付), '2999/12/31 00:00:00')"
	xSql = xSql & "                    THEN 1 ELSE 0"
	xSql = xSql & "                END AS 赤字ﾌﾗｸﾞ"
	xSql = xSql & "             , CASE WHEN TBL_下位階層.投稿番号 Is Not Null"
	xSql = xSql & "                    THEN 1 ELSE 0"
	xSql = xSql & "                END AS 下位回答存在ﾌﾗｸﾞ"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               MP_掲示板回答 AS TBL_下位階層"
	xSql = xSql & "            ON MP_掲示板回答.投稿番号   = TBL_下位階層.投稿番号"
	xSql = xSql & "           AND MP_掲示板回答.回答親連番 = TBL_下位階層.回答親連番"
	xSql = xSql & "           AND MP_掲示板回答.階層CD     < TBL_下位階層.階層CD"
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "               MP_掲示板回答.投稿番号"
	xSql = xSql & "             , MP_掲示板回答.連番"
	xSql = xSql & "             , MP_掲示板回答.更新日付"
	xSql = xSql & "             , TBL_下位階層.投稿番号"
	xSql = xSql & "       ) AS TBL_下位階層"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号 = TBL_下位階層.投稿番号"
	xSql = xSql & "   AND MP_掲示板回答.連番     = TBL_下位階層.連番"
	'○ ツリー表示制御用JOIN -- 自分への回答に対してツリー表示制御を行う	
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MP_掲示板回答 AS TBL_表示制御対象"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号   = TBL_表示制御対象.投稿番号"
	xSql = xSql & "   AND MP_掲示板回答.回答親連番 = TBL_表示制御対象.回答親連番"
	xSql = xSql & "   AND MP_掲示板回答.連番       = TBL_表示制御対象.回答対象連番"
	xSql = xSql & " WHERE MP_掲示板新規.投稿番号 IN (" & xstrDispToukouCSV & ")"
	xSql = xSql & "   AND MP_掲示板回答.投稿番号 Is Not Null"
	If xintUserKbn <> 1 Then
		'ASPIT管理者以外の場合のみ下記条件を追加
		xSql = xSql & "   AND (    MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
		xSql = xSql & "        OR (    MP_掲示板回答.回答元企業区分 = " & xintUserKbn
		xSql = xSql & "            AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "            AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           )"
		xSql = xSql & "        OR (    MP_掲示板回答.回答先企業区分 = " & xintUserKbn
		xSql = xSql & "            AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "            AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           )"
		xSql = xSql & "       )"
	End If
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       MP_掲示板新規.投稿番号 desc"
	xSql = xSql & "     , MP_掲示板回答.回答親連番"
	xSql = xSql & "     , MP_掲示板回答.階層CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKtCnt, aparrKtData, False)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "meisai.asp", "afGetListData", xSql, apstrtProcid)
			Exit Function
	End Select
	
	'正常終了
	afGetListData = True
End Function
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
	Dim xIdx			'ループカウンタ_投稿番号
	Dim xJdx			'ループカウンタ_回答
	Dim xKdx			'ループカウンタ_回答(DIV閉じ用)
	Dim xintAmountDIV	'DIV出力回数
	Dim xblnBreakDIV	'回答DIV閉じるﾌﾗｸﾞ
	Dim xstrBgColor		'背景色
	Dim xstrFontColor	'タイトル文字色
	Dim xintIndent		'インデント数
	Dim xOnload
	
	xOnload = ""
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		xOnload = "parent.document.getElementsByName('fraMeisai')[0].style.height = document.height;"
	End If
%>
<BODY style="margin:0px;" onload="afSendSqlWhere('<%= apstrSqlWhere%>');<%=xOnload%>">

<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
<DIV id="divAll" style="width:<%= P_CON_MAX_WIDTH%>px; height:100%; overflow-y:hidden; overflow-x:auto;">
<%Else%>
<DIV id="divAll" style="width:<%= P_CON_MAX_WIDTH%>px; height:100%;">
<%End If%>
	<TABLE align="center" width="<%= P_CON_DISPLAY_WIDTH%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
	<%'******** ページ上部(ヘッダ) ********%>
	<TR height="23px">
		<TD>
			<DIV id="divTop" style="width:<%= (P_CON_DISPLAY_WIDTH - 20)%>px; height:100%;">
				<TABLE align="left" width="100%"  border="0" cellspacing="1" cellpadding="0">
				<%'======== ページ操作部 ========%>
				<TR>
					<%'-------- 前ページへ --------%>
					<TD width="20%" valign="bottom" style="text-align:left;">
						<%If apblnShowPrev Then%>
						<A href="javascript:frmKensaku.hidMovePage.value=<%= apintPageCurrent - 1%>;frmKensaku.submit();">前の<%= apintDispNum%>件</A>
						<%End If%>
					</TD>
					<%'-------- ページ指定 --------%>
					<TD width="60%" valign="bottom" style="text-align:center;">
						件数：&nbsp;<STRONG><%= apintKjCntAll%></STRONG>件
						<%If (apintPageTotal > 1) Then%>
						(
						<SELECT name="selFromYear" onchange="frmKensaku.hidMovePage.value=this.value;frmKensaku.submit();">
							<%For xIdx = 1 To apintPageTotal%>
							<OPTION value="<%=xIdx%>" <%If xIdx = apintPageCurrent Then Response.Write("selected")%>><%=xIdx%></OPTION>
							<%Next%>
						</SELECT>
						/&nbsp;<%= apintPageTotal%>ページ&nbsp;)
						<%End If%>
					</TD>
					<%'-------- 次ページへ --------%>
					<TD width="20%" valign="bottom" style="text-align:right;">
						<%If apblnShowNext Then%>
						<A href="javascript:frmKensaku.hidMovePage.value=<%= apintPageCurrent + 1%>;frmKensaku.submit();">次の<%= apintDispNum%>件</A>
						<%End If%>
					</TD>
				</TR>
				<%'======== 明細ヘッダ ========%>
				<TR>
					<TD style="text-align:left;" colspan="3">
						<TABLE  width="100%" cellspacing="1" cellpadding="0" border="0">
						<TR bgcolor="<%=P_CON_BGCOLOR_HEADER%>" height="20px">
							<TD width="7%"  nowrap align="center"></TD>
							<TD width="51%" nowrap align="center"><STRONG>タイトル</STRONG></TD>
							<TD width="24%" nowrap align="center"><STRONG>投稿／回答者</STRONG></TD>
							<TD width="18%" nowrap align="center"><STRONG>更新日時</STRONG></TD>
						</TR>
						</TABLE>
					</TD>
				</TR>
				</TABLE>
			</DIV>
		</TD>
	</TR>
	<%'******** ページ中部(明細表示) ********%>
	<TR>
		<TD valign="top">
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
			<DIV id="divMiddle" style="width:100%; height:100%; overflow:auto; overflow-x:hidden;">
		<%End If%>
<%'▼▼▼▼▼ 投稿番号ループ開始 ▼▼▼▼▼%>
<%For xIdx = 0 To (apintKjCnt - 1)%>
				<%
				'◆ 掲示板別設定 ◆
				
				'DIV出力件数初期化
				xintAmountDIV = 0
				
				'投稿毎の背景色設定
				If (xIdx Mod 2) = 1 Then
					xstrBgColor = P_CON_BGCOLOR_ODD
				Else
					xstrBgColor = P_CON_BGCOLOR_EVEN
				End If
				
				'タイトルのFontColor設定
				Select Case True
					Case CStr(Session("ComType")) = "1"
						'管理者 ⇒ 黒
						xstrFontColor = "black"
					Case (aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) = "1")
						'自回答 ⇒ 緑
						xstrFontColor = "green"
					Case ((aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) <> "1") And (aparrKjData(P_CON_ROW_KJ_FLG_READ, xIdx) <> "1"))
						'自投稿以外かつ未読 ⇒ 青
						xstrFontColor = "blue"
					Case ((aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) <> "1") And (aparrKjData(P_CON_ROW_KJ_FLG_READ, xIdx) = "1"))
						'自投稿以外かつ既読 ⇒ グレー
						xstrFontColor = "gray"
					Case Else
						'その他 ⇒ 黒
						xstrFontColor = "black"
				End Select
				%>
				<%'======== 掲示板情報 ========%>
				<TABLE width="<%= (P_CON_DISPLAY_WIDTH - 20)%>px" cellspacing="1" cellpadding="0" border="0">
				<TR bgcolor="<%=xstrBgColor%>" height="23px">
					<%'-------- アイコン画像 --------%>
					<TD nowrap width="7%" align="center">
						<TABLE width="100%" height="100%" cellspacing="0" cellpadding="0" border="0">
						<TR>
							<TD width="33%" style="text-align:center;">
								<%'重要アイコン -- 重要フラグが立っている場合に表示%>
								<%If (aparrKjData(P_CON_ROW_KJ_FLG_IMPRT, xIdx) = "1") Then%>
								<IMG src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16" style="vertical-align:middle;">
								<%End If%>
							</TD>
							<TD width="33%" style="text-align:center;">
								<%'添付アイコン -- 添付フラグが立っている場合に表示%>
								<%If (aparrKjData(P_CON_ROW_KJ_FLG_TEMP, xIdx) = "1") Then%>
								<IMG src="../image/mark/file.gif" WIDTH="12" HEIGHT="15" style="vertical-align:middle;">
								<%End If%>
							</TD>
							<TD width="34%" style="text-align:center;">
								<%'回答待ちアイコン -- 回答待ちフラグが立っている場合に表示%>
								<%If (aparrKjData(P_CON_ROW_KJ_FLG_WAIT, xIdx) = "1") Then%>
								<IMG src="../image/mark/arrow_yellowS.gif" WIDTH="14" HEIGHT="12" style="vertical-align:middle;">
								<%End If%>
								<%'未回答アイコン -- 未回答フラグが立っている場合に表示%>
								<%If (aparrKjData(P_CON_ROW_KJ_FLG_UNANS, xIdx) = "1") Then%>
								<IMG src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="12" style="vertical-align:middle;">
								<%End If%>
							</TD>
						</TR>
						</TABLE>
					</TD>
					<%'-------- 投稿ﾀｲﾄﾙ --------%>
					<TD nowrap width="51%" align="left">
						<TABLE width="100%" cellspacing="0" cellpadding="0" border="0">
						<TR>
							<TD width="20px" style="text-align:right;">
								<%If (aparrKjData(P_CON_ROW_KJ_FLG_EXISTANS, xIdx) = "1") Then%>
								<INPUT type="image" width="13" height="13" name="btnTree" src="../image/mark/tree_close.gif" style="margin-top:1px;margin-right:2px;" onclick="afTreeChangeToukou('<%= aparrKjData(P_CON_ROW_KJ_TOUKOU_NO, xIdx)%>', this);">
								<%End If%>
							</TD>
							<TD width="*">
								<A href="javascript:document.frmDetail.hidToukouCd.value='<%= aparrKjData(P_CON_ROW_KJ_TOUKOU_NO, xIdx)%>';document.frmDetail.submit();">
									<FONT color="<%= xstrFontColor%>">
										<%= cfGetHtmlDisplayStr(afGetTitleString(aparrKjData(P_CON_ROW_KJ_TITLE, xIdx)))%>
										<%If (aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) = "1") And ((aparrKjData(P_CON_ROW_KJ_NUM_MUSANS, xIdx) <> "0") Or (aparrKjData(P_CON_ROW_KJ_NUM_ANS, xIdx) <> "0")) Then%>
										(<%= aparrKjData(P_CON_ROW_KJ_NUM_ANS, xIdx)%><%If aparrKjData(P_CON_ROW_KJ_NUM_MUSANS, xIdx) <> "0" Then Response.Write("/" & aparrKjData(P_CON_ROW_KJ_NUM_MUSANS, xIdx))%>)
										<%End If%>
									</FONT>
								</A>
							</TD>
						</TR>
						</TABLE>
					</TD>
					<%'-------- 投稿者名(自投稿以外の場合表示) --------%>
					<TD width="24%" align="left">
						<%If (aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) <> "1") Then Response.Write( aparrKjData(P_CON_ROW_KJ_TOUKOU_NM, xIdx)) End If%>&nbsp;
					</TD>
					<%'-------- 更新日時(赤字ﾌﾗｸﾞが立っている場合赤字表示) --------%>
					<TD nowrap width="18%" align="left">
						<%If aparrKjData(P_CON_ROW_KJ_FLG_UPD_RED, xIdx) = "1" Then%>
						<FONT color="red">
						<%= Format(CDate(aparrKjData(P_CON_ROW_KJ_UPDDATE, xIdx)), "yyyy年mm月dd日") & " " & Format(CDate(aparrKjData(P_CON_ROW_KJ_UPDDATE, xIdx)), "hh:nn")%>
						</FONT>
						<%Else%>
						<%= Format(CDate(aparrKjData(P_CON_ROW_KJ_UPDDATE, xIdx)), "yyyy年mm月dd日") & " " & Format(CDate(aparrKjData(P_CON_ROW_KJ_UPDDATE, xIdx)), "hh:nn")%>
						<%End If%>
					</TD>
				</TR>
				</TABLE>
<%'▽▽▽▽▽ 回答ループ開始 ▽▽▽▽▽%>
<%If apintKtCnt > 0 Then%>
				<DIV id="divTreeToukou<%= aparrKjData(P_CON_ROW_KJ_TOUKOU_NO, xIdx)%>" style="display:none">
<%For xJdx = xJdx To (apintKtCnt - 1)%>
					<%
					'◆ 回答別設定 ◆
				
					'表示対象投稿番号のデータではない場合、ループから抜ける
					If aparrKjData(P_CON_ROW_KJ_TOUKOU_NO, xIdx) <> aparrKtData(P_CON_ROW_KT_TOUKOU_NO, xJdx) Then
						Exit For
					End If
				
					'タイトルのFontColor設定
					Select Case True
						Case CStr(Session("ComType")) = "1"
							'管理者 ⇒ 黒
							xstrFontColor = "black"
						Case (aparrKtData(P_CON_ROW_KT_FLG_SELFPOST, xJdx) = "1")
							'自回答 ⇒ 緑
							xstrFontColor = "green"
						Case ((aparrKtData(P_CON_ROW_KT_FLG_OTHREPOST, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_READ, xJdx) <> "1"))
							'被回答かつ未読 ⇒ 青
							xstrFontColor = "blue"
						Case ((aparrKtData(P_CON_ROW_KT_FLG_OTHREPOST, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_READ, xJdx) = "1"))
							'被回答かつ既読 ⇒ 灰
							xstrFontColor = "gray"
						Case Else
							'その他 ⇒ 黒
							xstrFontColor = "black"
					End Select
				
					'タイトルのインデント数設定
					xintIndent = CInt(aparrKtData(P_CON_ROW_KT_RANK_CD, xJdx))
					If xintIndent >= P_CON_MAX_INDENT_RANK Then
						xintIndent = P_CON_MAX_INDENT_RANK
					End If
					
					'階層CDが1以上の場合DIV出力
					If CInt(aparrKtData(P_CON_ROW_KT_RANK_CD, xJdx)) > 1 Then
					%>
					<DIV id="divTreeKaitou<%= aparrKtData(P_CON_ROW_KT_TOUKOU_NO, xJdx)%>_<%= aparrKtData(P_CON_ROW_KT_SEQ_NO, xJdx)%>" style="display:none">
					<%
					'DIV出力回数をカウントアップ
					xintAmountDIV = xintAmountDIV + 1
					End If
					
					%>
					<%'======== 回答情報 ========%>
					<TABLE width="<%= (P_CON_DISPLAY_WIDTH - 20)%>px" cellspacing="1" cellpadding="0" border="0">
					<TR bgcolor="<%=xstrBgColor%>" height="23px">
						<%'-------- アイコン画像 --------%>
						<TD nowrap width="7%" align="center">
							<TABLE width="100%" height="100%" cellspacing="0" cellpadding="0" border="0">
							<TR>
								<TD width="33%" style="text-align:center">
									<%'重要アイコン -- 重要フラグが立っている場合に表示%>
									<%If (aparrKtData(P_CON_ROW_KT_FLG_IMPRT, xJdx) = "1") Then%>
									<IMG src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16" style="vertical-align:middle;">
									<%End If%>
								</TD>
								<TD width="33%" style="text-align:center">
									<%'添付アイコン -- 添付フラグが立っている場合に表示%>
									<%If (aparrKtData(P_CON_ROW_KT_FLG_TEMP, xJdx) = "1") Then%>
									<IMG src="../image/mark/file.gif" WIDTH="12" HEIGHT="15" style="vertical-align:middle;">
									<%End If%>
								</TD>
								<TD width="34%" style="text-align:center">
									<%'回答待ちアイコン -- 自回答かつ要回答かつ未回答の場合に表示%>
									<%If ((aparrKtData(P_CON_ROW_KT_FLG_SELFPOST, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_MSTANS, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_ANSWERED, xJdx) <> "1")) Then%>
									<IMG src="../image/mark/arrow_yellowS.gif" WIDTH="14" HEIGHT="12" style="vertical-align:middle;">
									<%End If%>
									<%'未回答アイコン -- 被回答かつ要回答かつ未回答の場合に表示%>
									<%If ((aparrKtData(P_CON_ROW_KT_FLG_OTHREPOST, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_MSTANS, xJdx) = "1") And (aparrKtData(P_CON_ROW_KT_FLG_ANSWERED, xJdx) <> "1")) Then%>
									<IMG src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="12" style="vertical-align:middle;">
									<%End If%>
								</TD>
							</TR>
							</TABLE>
						</TD>
						<%'-------- 回答ﾀｲﾄﾙ --------%>
						<TD nowrap width="51%" align="left">
							<TABLE width="100%" cellspacing="0" cellpadding="0" border="0">
							<TR>
								<TD width="<%= 20 + (xintIndent * 20)%>px" style="text-align:right;">
									<%If (aparrKtData(P_CON_ROW_KT_FLG_TREE_EXIST, xJdx) = "1") Then%>
									<INPUT type="image" width="13" height="13" name="btnTree" src="../image/mark/tree_close.gif" style="margin-top:1px;margin-right:2px;" onclick="afTreeChangeKaitou('<%= aparrKtData(P_CON_ROW_KJ_TOUKOU_NO, xJdx)%>','<%= aparrKtData(P_CON_ROW_KT_FLG_TREE_SEQNO, xJdx)%>',this);">
									<%End If%>
								</TD>
								<TD nowrap width="*">
									<SPAN style="width:<%= 320 - (xintIndent * 20)%>px; overflow:hidden; text-overflow:ellipsis; color:<%= xstrFontColor%>;">
										<A href="javascript:document.frmDetail.hidToukouCd.value='<%= aparrKtData(P_CON_ROW_KT_TOUKOU_NO, xJdx)%>';document.frmDetail.hidSeqNo.value='<%= aparrKtData(P_CON_ROW_KT_SEQ_NO, xJdx)%>';document.frmDetail.submit();" style="color:<%= xstrFontColor%>;">
											<%= cfGetHtmlDisplayStr(aparrKtData(P_CON_ROW_KT_TITLE, xJdx))%>
										</A>
									</SPAN>
								</TD>
							</TR>
							</TABLE>
						</TD>
						<%'-------- 回答者名(自回答以外の場合表示) --------%>
						<TD width="24%" align="left">
							<%If (aparrKtData(P_CON_ROW_KT_FLG_SELFPOST, xJdx) <> "1") Then Response.Write(aparrKtData(P_CON_ROW_KT_TOUKOU_NM, xJdx)) End If%>&nbsp;
						</TD>
						<%'-------- 更新日時(赤字ﾌﾗｸﾞが立っている場合赤字表示) --------%>
						<TD nowrap width="18%" align="left">
							<%If aparrKtData(P_CON_ROW_KT_FLG_UPD_RED, xJdx) = "1" Then%>
							<FONT color="red">
							<%= Format(CDate(aparrKtData(P_CON_ROW_KT_UPDDATE, xJdx)), "yyyy年mm月dd日") & " " & Format(CDate(aparrKtData(P_CON_ROW_KT_UPDDATE, xJdx)), "hh:nn")%>
							</FONT>
							<%Else%>
							<%= Format(CDate(aparrKtData(P_CON_ROW_KT_UPDDATE, xJdx)), "yyyy年mm月dd日") & " " & Format(CDate(aparrKtData(P_CON_ROW_KT_UPDDATE, xJdx)), "hh:nn")%>
							<%End If%>
						</TD>
					</TR>
					</TABLE>
					<%
					'このデータ以下の表示制御対象となる回答が存在しない場合、作成した回答DIVを閉じる
					If (aparrKtData(P_CON_ROW_KT_FLG_TREE_EXIST, xJdx) <> "1") And (xintAmountDIV > 0) Then
						For xKdx = 1 To xintAmountDIV
					%>
					</DIV>
					<%
						Next
						'DIV出力回数クリア
						xintAmountDIV = 0
					End If
					%>
<%Next%>
				</DIV>
<%End If%>
<%'△△△△△ 回答ループ終了 △△△△△%>
<%Next%>
<%'▲▲▲▲▲ 投稿番号ループ終了 ▲▲▲▲▲%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
			</DIV>
		<%End If%>
		</TD>
	</TR>
	<%'******** ページ下部(リンク色説明) ********%>
	<TR height="40px">
		<TD style="text-align:left; vertical-align:middle;">
			※【リンク色】&nbsp;
			<FONT color="green">緑</FONT>：自投稿（回答）&nbsp;&nbsp;
			<FONT color="blue" >青</FONT>：未読&nbsp;&nbsp;
			<FONT color="gray" >ｸﾞﾚｰ</FONT>：既読&nbsp;&nbsp;
			<FONT color="black">黒</FONT>：閲覧のみ&nbsp;&nbsp;
		</TD>
	</TR>
	</TABLE>
</DIV>

<%'******** ページ遷移フォーム ********%>
<FORM name="frmKensaku" action="meisai.asp?hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" target="fraMeisai">
	<INPUT type="hidden" name="hidDispMode"            value="3">
	<INPUT type="hidden" name="hidMovePage"            value>
	<INPUT type="hidden" name="selDispNum"             value="<%= Request("selDispNum")%>">
	<INPUT type="hidden" name="hidProcid"              value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionId%>">
	<INPUT type="hidden" name="hidSysDate"             value="<%= apstrSysDate%>">
	<%'検索条件%>
	<INPUT type="hidden" name="txtKeyword"             value="<%= Request("txtKeyword")%>">
	<INPUT type="hidden" name="hidKeywordAnd"          value="<%= Request("hidKeywordAnd")%>">
	<INPUT type="hidden" name="chkKeywordTitle"        value="<%= Request("chkKeywordTitle")%>">
	<INPUT type="hidden" name="chkKeywordNaiyou"       value="<%= Request("chkKeywordNaiyou")%>">
	<INPUT type="hidden" name="chkKeywordToukou"       value="<%= Request("chkKeywordToukou")%>">
	<INPUT type="hidden" name="selFromYear"            value="<%= Request("selFromYear")%>">
	<INPUT type="hidden" name="selFromMonth"           value="<%= Request("selFromMonth")%>">
	<INPUT type="hidden" name="selFromDay"             value="<%= Request("selFromDay")%>">
	<INPUT type="hidden" name="selToYear"              value="<%= Request("selToYear")%>">
	<INPUT type="hidden" name="selToMonth"             value="<%= Request("selToMonth")%>">
	<INPUT type="hidden" name="selToDay"               value="<%= Request("selToDay")%>">
	<INPUT type="hidden" name="chkSearchImportant"     value="<%= Request("chkSearchImportant")%>">
	<INPUT type="hidden" name="chkSearchFile"          value="<%= Request("chkSearchFile")%>">
	<INPUT type="hidden" name="chkSearchUnread"        value="<%= Request("chkSearchUnread")%>">
	<INPUT type="hidden" name="chkSearchUnanswer"      value="<%= Request("chkSearchUnanswer")%>">
	<INPUT type="hidden" name="chkSearchWait"          value="<%= Request("chkSearchWait")%>">
	<INPUT type="hidden" name="hidPrevSqlWhere"        value="<%= apstrSqlWhere%>">
</FORM>

<%'******** 詳細画面遷移フォーム ********%>
<FORM name="frmDetail" action="detail.asp?hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" target="_parent">
	<INPUT type="hidden" name="hidToukouCd"            value>
	<INPUT type="hidden" name="hidSeqNo"               value>
	<INPUT type="hidden" name="hidToukouCdCsv"         value="<%= apstrToukouCdCsv%>">
	<INPUT type="hidden" name="hidProcid"              value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionId%>">
	<INPUT type="hidden" name="hidSysDate"             value="<%= apstrSysDate%>">	
	<%'検索条件%>
	<INPUT type="hidden" name="hidSrcKeyWord"          value="<%= Request("txtKeyword")%>">
	<INPUT type="hidden" name="hidSrcKeyWordRdoAnd"    value="<%= Request("hidKeywordAnd")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkTitle"  value="<%= Request("chkKeywordTitle")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkNaiyou" value="<%= Request("chkKeywordNaiyou")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkToukou" value="<%= Request("chkKeywordToukou")%>">
	<INPUT type="hidden" name="hidSrcFromYear"         value="<%= Request("selFromYear")%>">
	<INPUT type="hidden" name="hidSrcFromMonth"        value="<%= Request("selFromMonth")%>">
	<INPUT type="hidden" name="hidSrcFromDay"          value="<%= Request("selFromDay")%>">
	<INPUT type="hidden" name="hidSrcToYear"           value="<%= Request("selToYear")%>">
	<INPUT type="hidden" name="hidSrcToMonth"          value="<%= Request("selToMonth")%>">
	<INPUT type="hidden" name="hidSrcToDay"            value="<%= Request("selToDay")%>">
	<INPUT type="hidden" name="hidSrcChkImportant"     value="<%= Request("chkSearchImportant")%>">
	<INPUT type="hidden" name="hidSrcChkFile"          value="<%= Request("chkSearchFile")%>">
	<INPUT type="hidden" name="hidSrcChkUnread"        value="<%= Request("chkSearchUnread")%>">
	<INPUT type="hidden" name="hidSrcChkUnanswer"      value="<%= Request("chkSearchUnanswer")%>">
	<INPUT type="hidden" name="hidSrcChkWait"          value="<%= Request("chkSearchWait")%>">
	<INPUT type="hidden" name="hidSrcPrevSqlWhere"     value="<%= apstrSqlWhere%>">
</FORM>

</BODY>
</HTML>
<%
End Sub
%>

<%
Function afGetTitleString(vstrTitle)
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: vstrTitle  : 変換対象ﾀｲﾄﾙ
'*  戻り値　　: 投稿タイトル文字列を省略した文字列を返却する
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xstrTitle
	
	'表示文字サイズ以上の場合、省略
	If afShiftLenB(vstrTitle) > P_CON_TITLE_DROP_LENGTH Then
		xstrTitle = afShiftLeftB(vstrTitle, P_CON_TITLE_DROP_LENGTH) & "..."
	Else
		xstrTitle = vstrTitle
	End If
	
	'文字列を返却	
	afGetTitleString = xstrTitle
	
End Function
%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: Sub asDisplayMsg()
'*  版数　　　: 001
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xstrMsg
	
	Select Case apintMsgCd
		Case 1
			xstrMsg = "検索データはありませんでした"
		Case 99
			xstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	'HTML作成
%>
<BODY onload="afSendSqlWhere('<%= apstrSqlWhere%>');">
<TABLE width="<%= P_CON_MAX_WIDTH%>px" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<TR align="center">
	<TD NOWRAP align="center">
		<FONT color="red"><STRONG><%=xstrMsg%></STRONG></FONT>
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>