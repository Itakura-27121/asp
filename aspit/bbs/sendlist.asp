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
'*  ﾌｧｲﾙ名		: kaitou.asp
'*  版数		: 001
'*  機能概要	: 回答入力画面を表示する
'*  備考		:
'*  更新履歴	: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴    : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴    : Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*  更新履歴　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
	'■ 定数宣言
	'投稿先データ列
	Const P_CON_ROW_KIGYO_CD   = 0
	Const P_CON_ROW_KIGYO_NM   = 1
	Const P_CON_ROW_TENPO_CD   = 2
	Const P_CON_ROW_TENPO_NM   = 3
	Const P_CON_ROW_FLG_ANSWER = 4
	Const P_CON_ROW_FLG_READ   = 5
	'色設定
	Const P_CON_COLOR_HEADER = "#F97C00"
	
	'■ 変数宣言
	Dim apintMsgCd		'メッセージコード
	Dim apstrToukouCd	'投稿番号
	Dim apintMode		'処理モード変数
						'  1:初期表示 ⇒ 全てのリストを表示
						'  2:検索表示 ⇒ 検索対象のリストを表示
	Dim apstrtProcid	'PGIDを設定
	'検索条件
	Dim apblnUnReaded	'未読
	Dim apblnUnAnswered	'未回答
	'投稿先一覧
	Dim apintListCnt	'一覧リスト件数
	Dim aparrListData()	'一覧リストデータ
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>
<TITLE>投稿先一覧</TITLE>
<%
	'PGIDを取得
	apstrtProcid	 = Request("hidProcid")	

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
	
	'引継値を取得
	apstrToukouCd   = Request("hidToukouCd")			'投稿番号
	If Request("hidMode") = "" Then						'処理モード
		apintMode = 1
	Else
		apintMode = CInt(Request("hidMode"))
	End If
	If apintMode = 1 Then
		apblnUnReaded   = False
		apblnUnAnswered = False
	Else
		apblnUnReaded   = (Request("chkUnReaded") = "on")
		apblnUnAnswered = (Request("chkUnAnswered") = "on")
	End If
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("sendList.asp", "asMain", apstrtProcid)
		'エラーメッセージ表示
		apintMsgCd = 99
		Call asDisplayMsg
		Exit Sub
	End If
	
	'投稿先一覧を取得
	If Not afGetListData() Then
		'データベース接続解除
		Call cfCloseDatabase
		'エラーメッセージ表示
		Call asDisplayMsg
		Exit Sub
	End If
			
	'データベース接続解除
	Call cfCloseDatabase
			
	'HTML作成
	Call asMakeHTML
	
End Sub
%>


<%
Function afGetListData()
'************************************************************************
'*  関数名　　: Function afGetListData() 
'*  版数　　　: 001
'*  機能概要　: 投稿先一覧取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintUserKbn
	Dim xintPgKbn
	
	afGetListData = False
	
	'ログイン者の企業区分を設定
	If CInt(Session("ComType")) = 4 Then
		afGetListData = 3
	Else
		afGetListData = CInt(Session("ComType"))
	End If
	'共通関数用のプログラム区分を設定
	If (apstrtProcid = "bbs") Then
		xintPgKbn = 1
	Else
		xintPgKbn = 2
	End If
	
	'一覧取得SQL作成
	xSql = ""
	xSql = xSql & "SELECT TBL_取引先.企業CD"
	xSql = xSql & "     , TBL_取引先.企業名称"
	xSql = xSql & "     , TBL_取引先.店舗CD"
	xSql = xSql & "     , TBL_取引先.店舗名称"
	xSql = xSql & "     , CASE WHEN TBL_回答済み.回答元企業区分 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 回答済みﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_既読.投稿先企業区分 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 閲覧済みﾌﾗｸﾞ"

	xSql = xSql & "  FROM ( SELECT TBL_取引先.* "
	xSql = xSql & "           FROM (" & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
	                                                                       , Session("ComCd") _
	                                                                       , Session("BrcCd") _
	                                                                       , xintPgKbn _
	                                                                       , 0)
	xSql = xSql & "                ) AS TBL_取引先"
	If (   ((xintPgKbn = 1) And (CInt(Session("ComType")) = 2)) _
		Or ((xintPgKbn = 1) And (CInt(Session("ComType")) = 3)) _
		Or ((xintPgKbn = 2) And (CInt(Session("ComType")) = 3)) _
		Or ((xintPgKbn = 2) And (CInt(Session("ComType")) = 4))) Then
		xSql = xSql & "           LEFT JOIN M_店舗詳細 "
		xSql = xSql & "             ON TBL_取引先.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "            AND TBL_取引先.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "            AND TBL_取引先.企業区分 = 3 "
		xSql = xSql & "           LEFT JOIN M_企業修正 "
		xSql = xSql & "             ON TBL_取引先.企業CD = M_企業修正.企業CD "
		xSql = xSql & "            AND TBL_取引先.企業区分 = 3 "
		xSql = xSql & "          WHERE ( CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "                       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "                       ELSE '9999/99/99' "
		xSql = xSql & "                  END "
		xSql = xSql & "                ) >= '" & Format(now,"yyyy/mm/dd") & "'"
	End If
	xSql = xSql & "       ) AS TBL_取引先"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 投稿先企業区分"
	xSql = xSql & "          FROM M_掲示板投稿先"
	xSql = xSql & "         WHERE 投稿番号     = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND 投稿先企業CD = 999999999"
	xSql = xSql & "           AND 投稿先店舗CD = 99999"
	xSql = xSql & "       ) TBL_ALL企業"
	xSql = xSql & "    ON TBL_取引先.企業区分 = TBL_ALL企業.投稿先企業区分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 投稿先企業区分"
	xSql = xSql & "             , 投稿先企業CD"
	xSql = xSql & "          FROM M_掲示板投稿先"
	xSql = xSql & "         WHERE 投稿番号     = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND 投稿先企業CD <> 999999999"
	xSql = xSql & "           AND 投稿先店舗CD = 99999"
	xSql = xSql & "       ) TBL_ALL店舗"
	xSql = xSql & "    ON TBL_取引先.企業区分 = TBL_ALL店舗.投稿先企業区分"
	xSql = xSql & "   AND TBL_取引先.企業CD   = TBL_ALL店舗.投稿先企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 投稿先企業区分"
	xSql = xSql & "             , 投稿先企業CD"
	xSql = xSql & "             , 投稿先店舗CD"
	xSql = xSql & "          FROM M_掲示板投稿先"
	xSql = xSql & "         WHERE 投稿番号     = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND 投稿先企業CD <> 999999999"
	xSql = xSql & "           AND 投稿先店舗CD <> 99999"
	xSql = xSql & "       ) TBL_個別"
	xSql = xSql & "    ON TBL_取引先.企業区分 = TBL_個別.投稿先企業区分"
	xSql = xSql & "   AND TBL_取引先.企業CD   = TBL_個別.投稿先企業CD"
	xSql = xSql & "   AND TBL_取引先.店舗CD   = TBL_個別.投稿先店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 回答元企業区分"
	xSql = xSql & "             , 回答元企業CD"
	xSql = xSql & "             , 回答元店舗CD"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "         WHERE 投稿番号       = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND 回答対象連番   = 0"
	xSql = xSql & "           AND 回答先企業区分 = " & afGetListData
	xSql = xSql & "           AND 回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND 回答先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "       ) AS TBL_回答済み"
	xSql = xSql & "    ON TBL_取引先.企業区分 = TBL_回答済み.回答元企業区分"
	xSql = xSql & "   AND TBL_取引先.企業CD   = TBL_回答済み.回答元企業CD"
	xSql = xSql & "   AND TBL_取引先.店舗CD   = TBL_回答済み.回答元店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 投稿先企業区分"
	xSql = xSql & "             , 投稿先企業CD"
	xSql = xSql & "             , 投稿先店舗CD"
	xSql = xSql & "          FROM M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "         WHERE 投稿番号       = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND 連番           = 0"
	xSql = xSql & "           AND 投稿元企業区分 = " & afGetListData
	xSql = xSql & "           AND 投稿元企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND 投稿元店舗CD   = " & Session("BrcCd")
	xSql = xSql & "           AND 既読ﾌﾗｸﾞ       = 1"
	xSql = xSql & "       ) AS TBL_既読"
	xSql = xSql & "    ON TBL_取引先.企業区分 = TBL_既読.投稿先企業区分"
	xSql = xSql & "   AND TBL_取引先.企業CD   = TBL_既読.投稿先企業CD"
	xSql = xSql & "   AND TBL_取引先.店舗CD   = TBL_既読.投稿先店舗CD"
	xSql = xSql & " WHERE (   TBL_ALL企業.投稿先企業区分 Is Not Null"
	xSql = xSql & "        OR TBL_ALL店舗.投稿先企業区分 Is Not Null"
	xSql = xSql & "        OR TBL_個別.投稿先企業区分 Is Not Null"
	xSql = xSql & "       )"
	If apblnUnReaded Then
		xSql = xSql & "   AND TBL_既読.投稿先企業区分 Is Null"
	End If
	If apblnUnAnswered Then
		xSql = xSql & "   AND TBL_回答済み.回答元企業区分 Is Null"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintListCnt, aparrListData, False)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "sendList.asp", "afGetListData", xSql, apstrtProcid)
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
	Dim xIdx			'ループカウンタ
%>
<BODY>

<TABLE width="670px" align="center" cellspacing="0" cellpadding="0" border="0">
<%'******** 処理ボタン ********%>
<TR>
	<TD style="text-align:center">
		<TABLE width="500px" cellspacing="0" cellpadding="0" border="0">
		<TR>
			<TD style="text-align:right">
				<INPUT type="image" width="85" height="27" name="btnClose" src="../Image/button/close.gif" value="閉じる" onclick="window.close();">
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** 検索ボタン ********%>
<TR>
	<TD style="text-align:center">
		<FORM name="frmKensaku" action="sendList.asp" method="post">
		<TABLE width="650px" cellspacing="0" cellpadding="0" border="0">
		<TR>
			<TD width="40%" style="text-align:left;vertical-align:middle;">
				検索条件：&nbsp;
				<INPUT type="checkbox" name="chkUnReaded" <%If apblnUnReaded Then Response.Write("checked") End If%>>未読&nbsp;&nbsp;
				<INPUT type="checkbox" name="chkUnAnswered" <%If apblnUnAnswered Then Response.Write("checked") End If%>>未回答&nbsp;&nbsp;
			</TD>
			<TD width="*" style="text-align:left;">
				<INPUT type="image" width="85" height="27" name="btnKensaku" src="../Image/button/kensaku.gif" value="検索" onclick="document.frmKensaku.submit();">
			</TD>
		</TR>
		</TABLE>
		<INPUT type="hidden" name="hidMode"     value="2">
		<INPUT type="hidden" name="hidToukouCd" value="<%= apstrToukouCd%>">
		<INPUT type="hidden" name="hidProcid"   value="<%= apstrtProcid%>">
		</FORM>
	</TD>
</TR>
<%'******** ヘッダ行 ********%>
<TR>
	<TD style="text-align:left">
		<TABLE width="650px" cellspacing="0" cellpadding="2" border="1">
		<TR>
			<TD width="6%" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>回答</STRONG></FONT>
			</TD>
			<TD width="6%" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>閲覧</STRONG></FONT>
			</TD>
			<TD width="10%" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>コード</STRONG></FONT>
			</TD>
			<TD width="38%" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>企業名称</STRONG></FONT>
			</TD>
			<TD width="7%" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>コード</STRONG></FONT>
			</TD>
			<TD width="*" style="text-align:center" bgcolor="<%= P_CON_COLOR_HEADER%>">
				<FONT color="white"><STRONG>店舗・営業所名称</STRONG></FONT>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** 投稿先一覧 ********%>
<%If apintListCnt > 0 Then%>
<TR>
	<TD>
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
		<DIV style="position:relative; width:100%; height:227px; overflow:auto;overflow-x:hidden;z-index:1; top:0px; left:0px;" style="text-align:left">
	<%End If%>
			<TABLE width="650px" cellspacing="0" cellpadding="2" border="1">
			<%For xIdx = 0 To (apintListCnt - 1)%>
			<TR>
				<TD width="6%" style="text-align:center">
					<%If aparrListData(P_CON_ROW_FLG_ANSWER, xIdx) = "1" Then%>
					済
					<%Else%>
					<FONT color="red">未</FONT>
					<%End If%>
				</TD>
				<TD width="6%" style="text-align:center">
					<%If aparrListData(P_CON_ROW_FLG_READ, xIdx) = "1" Then%>
					既読
					<%Else%>
					<FONT color="red">未読</FONT>
					<%End If%>
				</TD>
				<TD width="10%" style="text-align:right">
					<%= aparrListData(P_CON_ROW_KIGYO_CD, xIdx)%>
				</TD>
				<TD width="38%" style="text-align:left">
					<%= aparrListData(P_CON_ROW_KIGYO_NM, xIdx)%>&nbsp;
				</TD>
				<TD width="7%" style="text-align:right">
					<%If aparrListData(P_CON_ROW_TENPO_CD, xIdx) <> "0" Then%>
					<%= aparrListData(P_CON_ROW_TENPO_CD, xIdx)%>
					<%Else%>
					&nbsp;
					<%End If%>
				</TD>
				<TD width="*" style="text-align:left">
					<%= aparrListData(P_CON_ROW_TENPO_NM, xIdx)%>&nbsp;
				</TD>
			</TR>
			<%Next%>
		</TABLE>
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
		</DIV>
	<%End If%>
	</TD>
</TR>
</TABLE>
<%End If%>


</BODY>
</HTML>
<%
End Sub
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
		Case 99
			xstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
	End Select
	
	'HTML作成
%>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center" valign="bottom">
	<TD nowrap align="center">
		<FONT color="red"><STRONG><%=xstrMsg%></STRONG></FONT>
	</TD>
</TR>
<TR>
	<TD style="height:20px;"></TD>
</TR>
<TR align="center" valign="top">
	<TD nowrap align="center">
		<INPUT type="image" width="85" height="27" name="btnClose" src="../Image/button/close.gif" value="閉じる" onclick="window.close();">
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>