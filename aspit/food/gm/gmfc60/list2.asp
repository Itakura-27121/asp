<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名		: list2.asp
'*  版数			: 001
'*  機能概要		: 補助科目設定状態を一覧表示
'*  備考			:
'*  更新履歴		: 2006/02/22 Rev 6.2.23 新規作成 by Abe
'*                  : 2011/05/09 Rev 11.5.9 科目名称取得の条件追加 by 木下
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agstrHojyoKamokuCd	'補助科目CD
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub	

	'SQL文
	xStr = " select  "
	xStr = xStr & "	M_科目.科目CD, M_科目.科目名称, M_補助科目.補助科目CD, M_補助科目.補助科目名称, "
	xStr = xStr & "	case when 科目設定.科目件数 is null then '　' else '有' end as 科目設定,  "
	xStr = xStr & "	case when 補助科目設定.補助科目件数 is null then '　' else '有' end as 補助科目設定  "
	xStr = xStr & "from M_科目 left join M_補助科目 on  "
	xStr = xStr & "	M_科目.企業CD = M_補助科目.企業CD and   "
	xStr = xStr & "	M_科目.科目CD = M_補助科目.科目CD "
	xStr = xStr & "left join (  "
	xStr = xStr & " 	select count(科目CD) as 科目件数, 科目CD, 地区CD, 店舗CD from M_経費実績入力支援  "
	xStr = xStr & " 	where 科目CD <> 0 and 補助科目CD = 0 and 企業CD = " & Session("wk_ComCd")
	If CStr(Request("hidTenpoCd")) <> "0" Then
		' 店舗が選択された場合は地区CDを0に固定
		xStr = xStr & "	and 地区CD = 0 "
	Else
		xStr = xStr & "	and 地区CD = " & Request("hidTikuCd")
	End If
	xStr = xStr & " 	and 店舗CD = " & Request("hidTenpoCd")
''	xStr = xStr & " 	and 地区CD = " & Request("hidTikuCd") & " and 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr & " 	group by 地区CD, 店舗CD, 科目CD "
	xStr = xStr & " ) as 科目設定 on  "
	xStr = xStr & " 	M_科目.科目CD = 科目設定.科目CD  "
	xStr = xStr & " left join (  "
	xStr = xStr & " 	select count(科目CD) as 補助科目件数, 科目CD, 補助科目CD, 地区CD, 店舗CD from M_経費実績入力支援  "
	xStr = xStr & " 	where 補助科目CD <> 0 and 企業CD = " & Session("wk_ComCd")
	If CStr(Request("hidTenpoCd")) <> "0" Then
		' 店舗が選択された場合は地区CDを0に固定
		xStr = xStr & "	and 地区CD = 0 "
	Else
		xStr = xStr & "	and 地区CD = " & Request("hidTikuCd")
	End If
	xStr = xStr & " 	and 店舗CD = " & Request("hidTenpoCd")
''	xStr = xStr & " 	and 地区CD = " & Request("hidTikuCd") & " and 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr & " 	group by 地区CD, 店舗CD, 科目CD, 補助科目CD "
	xStr = xStr & " ) as 補助科目設定 on  "
	xStr = xStr & " 	M_補助科目.科目CD = 補助科目設定.科目CD "
	xStr = xStr & " 	and M_補助科目.補助科目CD = 補助科目設定.補助科目CD "
	xStr = xStr & " where M_科目.企業CD = " & Session("wk_ComCd")
	xStr = xStr & " and M_科目.経費区分 = 1 "
	xStr = xStr & " and M_科目.集計区分 = 0 "
	xStr = xStr & " order by M_科目.科目CD, M_補助科目.補助科目CD "

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		call asErrorHTML
	case else
	'HTML文作成
		call asEdithtml
	end select
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名		: Sub asEdithtml() 
'*  版数		: 001
'*  機能概要	: 検索データ表示HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by Abe
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
<%	'結果表示	
	call asKekkaTbl
%>
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名		: Sub asKekkaTbl() 
'*  版数		: 001
'*  機能概要	: 検索結果のテーブルHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by Abe
'************************************************************************
Dim xHrefS
Dim xHrefE

%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="55px" height="24px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">設定対象</font></td>
			<td width="150px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<font color="black"><%= Request("hidSelectName") %></font></td>
		</tr>
	</table>
	<table height="10px" BORDER="0"><td></td></table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td width="40px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="165px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">補助科目名称</font></td>
			<td width="35px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">設定</font></td></tr>
<%
			agstrHojyoKamokuCd=0
			aglngCnt = 0
			Do until aglngCnt > ubound(agstrTblData,2) %>
<%				xHrefS = "<a href=""javascript:frmMeisai.hidKamokuCd.value='" & agstrTblData(0,aglngCnt)
				xHrefS = xHrefS & "';frmMeisai.hidKamokuName.value='" & agstrTblData(1,aglngCnt)
				xHrefS = xHrefS & "';frmMeisai.hidHojyoKamokuCd.value='" & agstrTblData(2,aglngCnt)
				xHrefS = xHrefS & "';frmMeisai.hidHojyoKamokuName.value='" & agstrTblData(3,aglngCnt)
				xHrefS = xHrefS & "';frmMeisai.hidTikuCd.value='" & Request("hidTikuCd")
				xHrefS = xHrefS & "';frmMeisai.hidTenpoCd.value='" & Request("hidTenpoCd")
				xHrefS = xHrefS & "';frmMeisai.submit();"">"
				xHrefE="</a>"
				if clng(agstrHojyoKamokuCd)<>clng(agstrTblData(0,aglngcnt)) then
%>
				<tr bgcolor="<% = MASTER_TABLE_SUBFIELD %>">
					<!--科目CD-->
					<td align="left" colspan="2">&nbsp;
					<a href="javascript:frmMeisai.hidKamokuCd.value='<%=agstrTblData(0,aglngCnt)%>';frmMeisai.hidKamokuName.value='<%=agstrTblData(1,aglngCnt)%>';frmMeisai.hidHojyoKamokuCd.value='0';frmMeisai.hidHojyoKamokuName.value='';frmMeisai.hidTikuCd.value='<%=Request("hidTikuCd")%>';frmMeisai.hidTenpoCd.value='<%=Request("hidTenpoCd")%>';frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
					<!--設定-->
					<td align="center"><% = agstrTblData(4,aglngCnt) %></td></tr>
<%				end if
				' 補助科目があるならば表示
				If agstrTblData(2, aglngCnt) <> "" Then %>
					<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
						<!--補助科目CD-->
						<td align="right"><%=xHrefS%><% = agstrTblData(2,aglngCnt) %><%=xHrefE%></td>
						<!--補助科目名称-->
						<td align="Left"><%=xHrefS%><% = agstrTblData(3,aglngCnt) %><%=xHrefE%></td>
						<!--設定-->
						<td align="center"><% = agstrTblData(5,aglngCnt) %></td></tr>
<%				End If %>

<%				agstrHojyoKamokuCd=agstrTblData(0,aglngCnt)
				aglngCnt = aglngCnt + 1
			Loop
%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidKamokuCd">
			<input type="hidden" name="hidKamokuName">
			<input type="hidden" name="hidHojyoKamokuCd">
			<input type="hidden" name="hidHojyoKamokuName">
			<input type="hidden" name="hidTikuCd">
			<input type="hidden" name="hidTenpoCd">
		</form>
		<form action="list2.asp" method="POST" name="frmKamokuList" target="_self" onsubmit="return false"></form>
	</table>
<%
end sub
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
'*  更新履歴	 : 2006/02/22 Rev 6.2.23 新規作成 by Abe
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">科目データなし</font></strong>
		</center>
		<p>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名		: Sub asDelHTML() 
'*  版数		: 001
'*  機能概要	: ユーザからのデータ削除時の処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by Abe
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		</center>
		<p>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: Dbエラー時のHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by Abe
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</center>
		<p>
	</body>
	</html>
	<%
end sub
%>
