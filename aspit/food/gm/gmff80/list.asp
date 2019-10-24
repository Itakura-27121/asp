<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 配送ルートグループマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//明細読込みフォームへ値をセット
function afDataSend(routeCd, routeNm)
{
	frmMeisai.hidRouteCd.value = routeCd;
	frmMeisai.hidRouteNm.value = routeNm;
	frmMeisai.hidEigyouCd.value = frmSearch.selBusyoList.options[frmSearch.selBusyoList.selectedIndex].value;
}

//営業所コンボ初期選択
function afComboInitSelect(code)
{
	var i;
	var selNum = frmSearch.selBusyoList.options.length;
	for (i = 0; i < selNum; i++) {
		if (frmSearch.selBusyoList.options[i].value == code) {
			frmSearch.selBusyoList.options[i].selected = true;
		}
	}
}
//-->
</SCRIPT>

<%
	call csSetCookie
	
	'■定数■
	Const DISP_NUM = 15		'表示件数
	
	'■変数■
	Dim aglngCnt			'カウンタ
	'営業所選択コンボボックス
	Dim apEigyouIdCnt       '営業所件数
	Dim apstrEigyouTbl()	'営業所格納変数
	Dim apSelEigyouCd
	'配送ルートリスト
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	
	'メイン
	Call asMain

Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'リストボックス用ﾃﾞｰﾀ読み込み（営業所）
	If asGetEigyouNameList = False Then Exit Sub
	
	'営業所選択初期値
	apSelEigyouCd = Request("selBusyoList")
	If isEmpty(Request("selBusyoList")) Then
		apSelEigyouCd = Session("Wk_BrcCd")
	End If
	
	%>	
	<BODY onload="afComboInitSelect(<% =apSelEigyouCd %>);">
	<CENTER>
	<%
	
	'**********営業所リスト選択部**********
	%>
	<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="0">
		<INPUT type="hidden" name="hidRcdNumber" value="0">
		<TABLE WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR>
			<TD NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<FONT color="white">営業所</FONT>
			</TD>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<SELECT size="1" id="BusyoCdList" name="selBusyoList" style="WIDTH:100%" value="<% = apSelEigyouCd %>"
				 onchange="parent.fraCommand.shinkiimg.click(); document.frmSearch.submit();">
				<%For aglngCnt = 0 To apEigyouIdCnt - 1%>
					<OPTION value="<% = apstrEigyouTbl(0, aglngCnt) %>" ><% = apstrEigyouTbl(1, aglngCnt) %></OPTION>
				<%Next%>
				</SELECT>
			</TD>
		</TR>
		</TABLE>
	</FORM>
	<%
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	If isEmpty(aglngRcdNum) Then
		aglngRcdNum = 0
	End If
	
	'検索データの取得
	xStr = afGetSqlSelectRouteTbl(Session("wk_ComCD"), apSelEigyouCd)
	agstrResultFlg = cfMkSearchTbl(xStr, Request("hidKensakuHoukou"), DISP_NUM, aglngRcdNum, aglngTotalData, agstrTblData, true)
	
	'検索結果に応じてHTML作成
	Select Case agstrResultFlg
		Case SQL_DATA_NONE	'データ無しの場合
			Call asNullHTML
			
		Case SQL_DATA_DEL	'他ユーザからのデータ削除時の場合
			Call asDelHTML
			
		Case SQL_NG			'エラー時の場合
			Call csOutputLogTxt(err.number, "afMain(list.asp):" & err.Description, "Error","gmff80")
			Call asErrorHTML
			
		Case Else			'取得成功の場合
			Call asEdithtml
	End Select
	
	%>
	</CENTER>
	</BODY>
	</HTML>
	<%
End Sub
%>

<%
Function asGetEigyouNameList()
'************************************************************************
'*  関数名　　: asGetKigyouName() 
'*  版数　　　: 001
'*  機能概要　: リストボックス用企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:  xflgas = 0 新規処理　　　= 1 更新処理
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim agstrResultFlg
	asGetEigyouNameList = False
	'データベース接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	xStr = ""
	xStr = xStr & "SELECT 営業所CD"
	xStr = xStr & "     , 営業所略称"
	xStr = xStr & "  FROM M_仕入先営業所"
	xStr = xStr & " WHERE 仕入先CD = " & Session("wk_ComCD")
	If Session("Wk_BrcCd") <> "0" Then
		xStr = xStr &  " AND 営業所CD = " & Session("Wk_BrcCd")
	Else
		'営業所"未設定"を追加
		xStr = xStr & " UNION SELECT 0, '" & EIGYO_NON_NM & "'"
	End If
	
	agstrResultFlg = cfMkArraySearchData(xStr,apEigyouIdCnt, apstrEigyouTbl, false)
	Select Case agstrResultFlg
		Case SQL_NG	'取得失敗
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asErrorHTML()
			Exit function
	End Select
	
	Call cfCloseDatabase
	
	asGetEigyouNameList = True
End Function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
	Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用

	'ページ判定処理
	Select Case agstrResultFlg
		Case BUTTON_NONE
		'初回検索時,残りデータ無しの処理
		Case BUTTON_BACK
		'最後のページのときの処理
			apblnNextBtn="disabled"
			apblnBackBtn=""
		Case BUTTON_BOTH
		'途中のページのときの処理
			apblnNextBtn=""
			apblnBackBtn=""
		Case BUTTON_NEXT
		'最初のページのときの処理
			apblnNextBtn=""
			apblnBackBtn="disabled"
	End Select
	
	'**********ページ切替えボタン部**********
	If agstrResultFlg <> BUTTON_NONE Then
	%>
	<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<TR>
			<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
			<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD>
		</TR>
	</TABLE>
	<%
	End If
	
	'検索結果HTML表示	
	Call asKekkaTbl
	
	'**********ページ切替時Submitフォーム**********
	%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="selBusyoList" value=<% = apSelEigyouCd %>>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
	</FORM>
	<%
	
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim apIntGroupCd	'配送ﾙｰﾄｸﾞﾙｰﾌﾟCDの保持変数
	
	'=====件数表示=====%>
	<TABLE WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR ALIGN="center">
			<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
				<FONT color=white>件数：</FONT>
				<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
				<FONT color=white>件（<% = aglngRcdNum/CInt(DISP_NUM)+1%> / <% = (aglngTotalData+CInt(DISP_NUM)-1)\CInt(DISP_NUM) %>ページ)</FONT>
			</TD>
		</TR>
	</TABLE>
	<% '=====タイトル表示===== %>
	<TABLE WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR>
			<TD width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>ｺｰﾄﾞ</FONT></TD>
			<TD width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>配送ﾙｰﾄ名称</FONT></TD>
		</TR>
	<%
	aglngCnt = 0
	apIntGroupCd =99999
	Do until aglngCnt > Ubound(agstrTblData, 2)
		'配送ﾙｰﾄｸﾞﾙｰﾌﾟCDがキーブレイクした場合、配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称を表示
		If Clng(apIntGroupCd) <> Clng(agstrTblData(0, aglngCnt)) Then
			apIntGroupCd = Clng(agstrTblData(0, aglngCnt))
			%>
		<TR bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<TD  colspan=2>
			<!-- 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称 -->
		<%	If cfSetSpace(agstrTblData(3,aglngCnt)) = "　" Then %>
			<%	= cfSetSpace(agstrTblData(3,aglngCnt))%>
		<%	Else %>
			<%	= agstrTblData(3,aglngCnt) %>
		<%	End If%>
			</TD>
		</TR>
	<%	Else %>	
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!-- 配送ﾙｰﾄCD -->
			<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>, '<% = agstrTblData(2,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
			<!-- 配送ﾙｰﾄ名称 -->
			<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>, '<% = agstrTblData(2,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(2,aglngCnt) %></a></TD>
		</TR>
	<%
		'カウントアップ
		aglngCnt = aglngCnt + 1
		End If
	Loop
	%>
	</TABLE>
	<% '=====明細ページ読込み用フォーム=====  %>
	<FORM action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<INPUT type="hidden" name="hidEditaleRouteCd" value=false>
		<INPUT type="hidden" name="hidFirstDisplay" value=true>
		<INPUT type="hidden" name="hidPhase" value="0">
		<INPUT type="hidden" name="hidSearchFlg" value=false>
		<INPUT type="hidden" name="hidEigyouCd">
		<INPUT type="hidden" name="hidRouteCd">
		<INPUT type="hidden" name="hidRouteNm">
		<INPUT type="hidden" name="hidWkTime" value="<% =Request("hidWkTime") %>">
	</FORM>
	<%
End Sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	%>
	<STRONG><FONT color=red>
		検索データはありませんでした
	</FONT></STRONG>
	<%
End Sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	%>
	<STRONG><FONT color=red>
		ユーザによりデータが削除されています。<BR>検索をやり直してください。
	</FONT></STRONG>
	<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	%>
	<STRONG><FONT color="red">
		<%= xStr %>処理がタイムアウトになりました<BR>時間をおいて再度実行してください
	</FONT></STRONG>
	<%
End Sub
%>