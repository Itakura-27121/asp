<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'*                  : 2007/11/13 Ver 7.11.13 備考表示制御機能追加対応  by Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>摘要管理マスタ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
Const TABLE_WIDTH = "500px"

'グローバルRequest変数定義
Dim aglngKigyoCd	    '企業CD
Dim aglngShiiresakiCd	'仕入先CD
Dim agintPhase		    'フェーズ

'グローバル変数定義
Dim agResultTbl()	'検索結果格納配列(OUT)
Dim agstrKakuninMessage(1)		'確認メッセージ
Dim agstrFlgNew(1)				'新規フラグ
	
	agstrFlgNew(0) = "登録"
	agstrFlgNew(1) = "更新"
	agstrKakuninMessage(0) = "以下の内容を登録しますか？"
	agstrKakuninMessage(1) = "以下の内容で更新しますか？"
	
	Call asTimerHtmlCommentStart
	Call asMain()
	Call asTimerHtmlCommentEnd

Response.End

Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	asTimeCheckPoint("セッションチェック後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	'企業/仕入先設定
	If  Request("hidComType") = 2 Then
		'企業選択
		aglngKigyoCd = Request("hidSelectCd")
		aglngShiiresakiCd = Session("WK_ComCD")
	Else
		'仕入先選択
		aglngKigyoCd = Session("WK_ComCD")
		aglngShiiresakiCd = Request("hidSelectCd")
	End If
	
	agintPhase = CInt(Request("hidPhase"))
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	asTimeCheckPoint("データベース接続後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．データ取得or更新
	Select Case agintPhase
	Case 0,1,6	'明細表示、更新キャンセル、更新確認
		If Not(asGetMeisai) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case 9		'更新処理⇒完了
		Call asKoushinHTML
		Call cfCloseDatabase
		Exit Sub
	End Select
	asTimeCheckPoint("データ取得後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	asTimeCheckPoint("データベース接続解除後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Select Case agintPhase
	Case 0,1	'明細表示、更新キャンセル
		Call asMeisaiHTML
	Case 6		'更新確認
		Call asKakuninHTML
	End Select
	asTimeCheckPoint("画面出力後")
	
End Sub


Function asGetMeisai
'************************************************************************
'*  関数名      : asGetMeisai()
'*  機能概要    : 明細データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
	
	asGetMeisai = False
	
	'検索SQL
	If  Request("hidComType") = 2 Then
	'仕入先にて
		xSql = "SELECT M_企業選択.企業CD,企業略称"
		xSql = xSql & ",CASE WHEN M_摘要管理.摘要区分 IS NULL THEN 9999 ELSE M_摘要管理.摘要区分 END"
		xSql = xSql & " FROM M_企業選択"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_企業.企業CD = M_企業選択.企業CD"
		xSql = xSql & " LEFT JOIN M_摘要管理"
		xSql = xSql & " ON M_摘要管理.企業CD = M_企業選択.企業CD AND M_摘要管理.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_企業選択.仕入先CD=" & aglngShiiresakiCd
		xSql = xSql & " AND M_企業選択.企業CD=" & aglngKigyoCd
	Else
	'企業にて
		xSql = "SELECT M_企業選択.仕入先CD,仕入先略称"
		xSql = xSql & ",CASE WHEN M_摘要管理.摘要区分 IS NULL THEN 9999 ELSE M_摘要管理.摘要区分 END"
		xSql = xSql & " FROM M_企業選択"
		xSql = xSql & " LEFT JOIN M_仕入先"
		xSql = xSql & " ON M_仕入先.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " LEFT JOIN M_摘要管理"
		xSql = xSql & " ON M_摘要管理.企業CD = M_企業選択.企業CD AND M_摘要管理.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_企業選択.企業CD=" & aglngKigyoCd
		xSql = xSql & " AND M_企業選択.仕入先CD=" & aglngShiiresakiCd
	End If

	'検索データの取得
	select case cfMkArraySearchData(xSql,xRcdCount,agResultTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe40")
		Call asDisplayMsg(1002)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		asHTMLDEBUGComment(xSql)
		call asDisplayMsg(3002)
		exit function
	end select
	
	asGetMeisai = True
	
End Function


Sub asMeisaiHTML
'************************************************************************
'*  関数名      : Sub asMeisaiHTML()
'*  版数        : 001
'*  機能概要    : 明細表示HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim apintFlgNew					'新規フラグ
Dim apintTekiyouKubun			'摘要区分
Dim xIdx		                '一時INDEX
Dim apstrChk(3)                 '摘要チェック判断
		
	'◆◆◆ ボタン「登録or更新」判定 ◆◆◆
	If CInt(agResultTbl(2,0)) = 9999 Then
		apintFlgNew = 0 '登録
	Else
		apintFlgNew = 1 '更新
	End If
	
	'◆◆◆ 選択摘要判定 ◆◆◆
	For xIdx = 0 To 3
		apstrChk(xIdx) = ""
	Next
	'更新キャンセル時
	If agintPhase = 1 Then
		'hidden摘要区分取得
		apintTekiyouKubun = Request("hidTekiyou")
	Else
		'DBより摘要区分取得
		apintTekiyouKubun = agResultTbl(2,0)
	End If
	If CInt(apintTekiyouKubun) = 9999 Then
		apintTekiyouKubun = 0
		apstrChk(0) = "checked"
	Else
		apstrChk(apintTekiyouKubun) = "checked"
	End If

%>
<script Language="JavaScript">
<!--
// 更新ボタン（登録ボタン）押下処理
function afUpdate()
{
	frmMeisai.hidPhase.value=6;
	frmMeisai.submit();
}
-->
</script>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" align="center">
	<form name="frmMeisai" method="post" action="meisai.asp?hidComType=<%=Request("hidComType")%>" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td align="center">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="100px"></colgroup>
		<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left"></colgroup>
		<tr height="23px">
			<td><font color="white">企業コード</font></td>
			<td><% =agResultTbl(0,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">企業名称</font></td>
			<td><% =agResultTbl(1,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">摘要区分</font></td>
			<td>
				<input type="radio" value="0" name="rdoTekiyou" onclick="hidTekiyou.value=0" <%=apstrChk(0)%>>使用不可
				<input type="radio" value="1" name="rdoTekiyou" onclick="hidTekiyou.value=1" <%=apstrChk(1)%>>コードのみ
				<input type="radio" value="2" name="rdoTekiyou" onclick="hidTekiyou.value=2" <%=apstrChk(2)%>>文言のみ
				<input type="radio" value="3" name="rdoTekiyou" onclick="hidTekiyou.value=3" <%=apstrChk(3)%>>コード＋文言
			</td>
		</tr>		
		</table>
		</td>
	</tr>
	<tr>
		<td>　</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="35%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="<% =agstrFlgNew(apintFlgNew) %>" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afUpdate()" id="btnUpdate" name="btnUpdate">
			</td>
			<td width="5%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="reset" value="リセット" style="HEIGHT: 23px; WIDTH: 85px" id="btnReset" name="btnReset">
			</td>
			<td width="30%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
<% If  Request("hidComType") = 2 Then %>
		<input type="hidden" name="hidSelectCd" value="<% =aglngKigyoCd %>">
<% Else %>
		<input type="hidden" name="hidSelectCd" value="<% =aglngShiiresakiCd %>">
<% End If %>
	<input type="hidden" name="hidTekiyou" value="<% =apintTekiyouKubun %>">
	<input type="hidden" name="hidFlgNew" value="<% =apintFlgNew %>">
	<input type="hidden" name="hidPhase" value="6">
	</form>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub


Sub asKakuninHTML
'************************************************************************
'*  関数名      : Sub asKakuninHTML()
'*  版数        : 001
'*  機能概要    : 更新確認HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim apintFlgNew					'新規フラグ
Dim apintTekiyouKubun			'摘要区分
Dim apstrTekiyou    			'摘要名称
Dim xIdx		                '一時INDEX
Dim apstrChk(3)                 '摘要チェック判断

	On Error Resume Next
	apintFlgNew = CInt(Request("hidFlgNew"))
	apintTekiyouKubun = CInt(Request("hidTekiyou"))
	On Error Goto 0
	
	apstrTekiyou=""
	Select Case apintTekiyouKubun
	Case 0	'使用不可
		apstrTekiyou = "使用不可"
	Case 1	'コードのみ
		apstrTekiyou = "コードのみ"
	Case 2	'文言のみ
		apstrTekiyou = "文言のみ"
	Case 3	'コード＋文言
		apstrTekiyou = "コード＋文言"
	end select
	
%>
<script Language="JavaScript">
<!--
// 更新ボタン（登録ボタン）押下処理
function afUpdate()
{
	frmMeisai.hidPhase.value=9;
	frmMeisai.submit();
}
// 戻るボタン押下処理
function afBack()
{
	frmMeisai.hidPhase.value=1;
	frmMeisai.submit();
}
-->
</script>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" align="center">
	<form name="frmMeisai" method="post" action="meisai.asp?hidComType=<%=Request("hidComType")%>" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td align="center">
			<font color="red"><% =agstrKakuninMessage(apintFlgNew) %></font>
		</td>
	</tr>
	<tr>
		<td align="center">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="100px"></colgroup>
		<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left"></colgroup>
		<tr height="23px">
			<td><font color="white">企業コード</font></td>
			<td><% =agResultTbl(0,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">企業名称</font></td>
			<td><% =agResultTbl(1,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">摘要</font></td>
			<td><% =apstrTekiyou %></td>
		</tr>
		</table>
		</td>
	</tr>
	<tr>
		<td>　</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="35%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="<% =agstrFlgNew(apintFlgNew) %>" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afUpdate()" id="btnUpdate" name="btnUpdate">
			</td>
			<td width="5%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="戻る" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afBack()" id="btnBack" name="btnBack">
			</td>
			<td width="30%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	
<% If  Request("hidComType") = 2 Then %>
		<input type="hidden" name="hidSelectCd" value="<% =aglngKigyoCd %>">
<% Else %>
		<input type="hidden" name="hidSelectCd" value="<% =aglngShiiresakiCd %>">
<% End If %>
	<input type="hidden" name="hidTekiyou" value="<% =apintTekiyouKubun %>">
	<input type="hidden" name="hidFlgNew" value="<% =apintFlgNew %>">
	<input type="hidden" name="hidPhase" value="1">
	</form>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub


Function asKoushinHTML
'************************************************************************
'*  関数名      : asKoushinHTML()
'*  機能概要    : 更新処理⇒完了（未登録時は新規登録）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'*              : 2007/11/13 Ver 7.11.13 備考表示制御機能追加対応  by Iiduka
'************************************************************************
Dim apintFlgNew					'新規フラグ
Dim apintTekiyouKubun			'摘要区分
Dim apintBikouKubun			    '備考区分
Dim xSql		            	'SQL文
Dim xRcdCount		            'レコード数(OUT)
	
	asKoushinHTML = False
	
	'Request変数取得
	On Error Resume Next
	apintFlgNew = CInt(Request("hidFlgNew"))
	apintTekiyouKubun = CInt(Request("hidTekiyou"))
	On Error Goto 0
	
	'備考区分設定
	apintBikouKubun = 0
	if apintTekiyouKubun <> 0 then
		apintBikouKubun = 1
	end if
	
	objConn.BeginTrans	'トランザクション開始
	
	'SQL文
	Select Case apintFlgNew
	Case 0	'新規登録
		xSql = "INSERT INTO M_摘要管理 (企業CD,仕入先CD,摘要区分,備考区分,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " VALUES"
		xSql = xSql & " (" & aglngKigyoCd
		xSql = xSql & "," & aglngShiiresakiCd
		xSql = xSql & "," & apintTekiyouKubun
		xSql = xSql & "," & apintBikouKubun
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & cfSetDateTime() & "')"
	Case 1	'更新
		xSql = "UPDATE M_摘要管理 SET"
		xSql = xSql & " 摘要区分=" & apintTekiyouKubun
		xSql = xSql & ",備考区分=" & apintBikouKubun
		xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & cfSetDateTime() & "'"
		xSql = xSql & " "
		xSql = xSql & "WHERE 仕入先CD=" & aglngShiiresakiCd
		xSql = xSql & " AND 企業CD=" & aglngKigyoCd
	End Select
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
		Select Case apintFlgNew
		Case 0	'新規登録
			Call asDisplayMsg(4)
		Case 1	'更新
			Call asDisplayMsg(5)
		End Select
	Else
		'エラー
		asHTMLComment(xSql)
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe40")
		Call csInsLog(1,xSql,0,Err.number,Err.description,False)
		Call asDisplayMsg(1004)
		
		objConn.RollbackTrans 'ロールバック
		exit function
		
	End If
	
	objConn.CommitTrans 'コミット
	
	asKoushinHTML = True
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>
