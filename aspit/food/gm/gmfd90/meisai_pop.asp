<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : meisai_pop.asp
'*  版数            : 001
'*  機能概要        : 営業所設定ポップアップ画面
'*  備考            :
'*  更新履歴        : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>営業所設定</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%

'グローバルRequest変数定義
Dim aglngKigyoCd	'企業CD
Dim agintPhase		'フェーズ
Dim agstrWkTime     'ワーク作成日時

'グローバル変数定義
Dim agResultTbl()	'検索結果格納配列
CONST G_COL_EIGYOSYOCD = 0 
CONST G_COL_EIGYOSYONAME = 1 
CONST G_COL_WORKEXIST = 2

	
	Call asMain()

Response.End

Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	aglngKigyoCd = Request("hidKigyoCd")
	agstrWkTime = Request("hidWkTime")
	agintPhase = CInt(Request("hidPhase"))
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．データ取得 OR 更新
	If agintPhase = 0 then  
		'初期表示時
		If Not(asGetMeisai)  Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'設定押下時
		If Not(afWorkUpdate)  Then
			Call cfCloseDatabase
			Exit Sub
		End If	
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	If agintPhase = 0 then  '初期表示時のみ
	'明細表示
		Call asMeisaiHTML
	End If
	
End Sub


Function asGetMeisai
'************************************************************************
'*  関数名      : asGetMeisai()
'*  機能概要    : 明細データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
	
	asGetMeisai = False
	
	'検索SQL
	xSql = "SELECT M_営業所.営業所CD,M_営業所.営業所名称"
	xSql = xSql & " ,CASE WHEN WM_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD IS NULL THEN 0 ELSE 1 END"
	xSql = xSql & " FROM ("
	'　　　↓営業所リスト↓
	xSql = xSql & "   SELECT M_仕入先営業所.営業所CD,M_仕入先営業所.営業所名称"
	xSql = xSql & "   FROM M_仕入先営業所設定"
	xSql = xSql & "   LEFT JOIN M_仕入先営業所"
	xSql = xSql & "     ON  M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
	xSql = xSql & "     AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
	xSql = xSql & "   WHERE M_仕入先営業所設定.仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & "     AND M_仕入先営業所設定.企業CD=" & aglngKigyoCd
	xSql = xSql & "   UNION "
	xSql = xSql & "   SELECT 9999 as 営業所CD,'全営業所' as 営業所名称"
	xSql = xSql & "   UNION "
	xSql = xSql & "   SELECT 0 as 営業所CD,'選択なし' as 営業所名称"
	xSql = xSql & " ) M_営業所"
	'　　　↓既登録データ（チェック判定用）↓
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "   SELECT 仕入先CD,営業所CD "
	xSql = xSql & "     FROM WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & "     WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "       AND 作成日時 ='" & agstrWkTime & "'"
	xSql = xSql & "       AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & "       AND 企業CD=" & aglngKigyoCd
	xSql = xSql & " ) WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & "   ON M_営業所.営業所CD = WM_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD"
	xSql = xSql & " ORDER BY CASE M_営業所.営業所CD WHEN 9999 then -1 else M_営業所.営業所CD END "
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,xRcdCount,agResultTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai_pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		asHTMLDEBUGComment(xSql)
		call asDisplayMsg(3002)
		exit function
	end select

	
	'既登録データの有無を調べる	
	xSql = " SELECT COUNT(仕入先CD)" 
	xSql = xSql & " FROM WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 ='" & agstrWkTime & "'"
	xSql = xSql & "   AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & "   AND 企業CD=" & aglngKigyoCd

	'検索データの取得
	select case cfGetSearchData(xSql,xRcdCount,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai_pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		call asDisplayMsg(1002)
		exit function
	end select
	
	'ワークにデータが存在しない場合→"全営業所"にチェックと同じ動き
	if xRcdCount = 0 then	
		agResultTbl(G_COL_WORKEXIST,0) = 1
	End If 
		
	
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
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'************************************************************************

Dim xIdx		'一時INDEX
Dim xChecked

	On Error Resume Next
	

%>
<script Language="JavaScript">
<!--
// 設定ボタン押下処理
function afUpdate(){
	//1つもﾁｪｯｸが無い場合エラー
	var xBlnChecked=false
	for (vIdx=0; vIdx<=frmEigyosyo.chkSentaku.length-1; vIdx++){
		if (frmEigyosyo.chkSentaku[vIdx].checked==true){
			xBlnChecked=true
		}
	}
	if (xBlnChecked==false){
		alert("1つ以上選択してください")
		return false;
	}
	frmEigyosyo.submit();
	parent.close()
}

//チェックボックス押下時処理
function afZenEigyosyoChecked(vValue,xChecked){

	if (vValue!="9999"){return}
	
	for (vIdx=1; vIdx<=frmEigyosyo.chkSentaku.length-1; vIdx++){
		if (xChecked==true){
			frmEigyosyo.chkSentaku[vIdx].disabled=true
		}else{
			frmEigyosyo.chkSentaku[vIdx].disabled=false
		}
	}
}

-->
</script>
<body onload="afZenEigyosyoChecked(frmEigyosyo.chkSentaku[0].value,frmEigyosyo.chkSentaku[0].checked)">
<form name="frmEigyosyo" method="post" action="meisai_pop.asp" target="_self" onsubmit="return false">

<table WIDTH="450px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td WIDTH="60%" align="left">
			<font style="font-size:14pt; font-weight:bold; ">《営業所設定》<font><td>
		<td WIDTH="20%" align="right">&nbsp;<td>
		<td WIDTH="20%" align="right">&nbsp;<td>
	</tr>	
	<tr>
		<td WIDTH="60%" align="left">&nbsp;<td>
		<td WIDTH="20%" align="right">
			<input type="button" value="設定" id="btnSettei" name="btnSettei" onclick="afUpdate()" style="height:23px; width:80px; background-color:pink;"><td>
		<td WIDTH="20%" align="right">
			<input type="button" value="閉じる" id="btnClose" name="btnClose" onclick="parent.close()" style="height:23px;width:80px;"><td>
	</tr>
</table>

<table WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">		 
	<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="center" WIDTH="50px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="center" WIDTH="100px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="center" WIDTH=""></colgroup>
	<tr height="23px">
		<td><font color="white">選択</font></td>
		<td><font color="white">営業所コード</font></td>
		<td><font color="white">営業所名称</font></td>
	</tr>
</table>

<DIV style="height:300px;width:470px;overflow-y:scroll">
	<table WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">		 
	 
	<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="center" WIDTH="50px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="right" WIDTH="100px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left" WIDTH=""></colgroup>
	<%For xIdx = 0 to Ubound(agResultTbl,2)%>
		<%
		'全営業所ﾁｪｯｸ有りの場合は、他営業所は無条件にﾁｪｯｸ有り
		If Trim(agResultTbl(G_COL_WORKEXIST,0)) = "1" AND Trim(agResultTbl(G_COL_EIGYOSYOCD,xIdx)) <> "9999" Then
			xChecked = "Checked"
		Else
			'それ以外の場合、ワークが存在する場合ﾁｪｯｸ
			If Trim(agResultTbl(G_COL_WORKEXIST,xIdx)) = "1" then 
				xChecked = "Checked"
			Else
				xChecked = ""
			End If		
		End if
		%>
		<tr height="23px">
			<td>
				<input type="checkbox" name="chkSentaku" value="<%=agResultTbl(G_COL_EIGYOSYOCD,xIdx)%>" <%=xChecked%>
				onclick="afZenEigyosyoChecked(this.value,this.checked)">
			</td>
			<td>
				<%If Trim(agResultTbl(G_COL_EIGYOSYOCD,xIdx)) = "9999" Then%>
					&nbsp;
				<%Else%>
					<%=agResultTbl(G_COL_EIGYOSYOCD,xIdx)%>
				<%End If%>
			</td>
			<td><%=agResultTbl(G_COL_EIGYOSYONAME,xIdx)%></td>
		</tr>
	<%Next%>		
	</table>
<DIV>


	<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidWkTime" value="<% =agstrWkTime %>">
</form>

</body>
</html>
<%
End Sub

Function afWorkUpdate
'************************************************************************
'*  関数名      : afWorkUpdate()
'*  機能概要    : WM_FTP出荷ﾃﾞｰﾀ更新営業所設定 の更新（DELETE-INSERT）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
Dim xIdx
Dim xEigyosyo
	
	afWorkUpdate = False
	
	On Error Resume Next
	
	'DELETE
	xSql = "DELETE FROM WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & " WHERE SessionID = '" & Session.sessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
	Else
		'エラー
		asHTMLComment(xSql)
		Call csOutputLogTxt(err.number, "afWorkUpdate(meisai_pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Call asDisplayMsg(1004)
		Exit Function
	End If
	
	xEigyosyo = split(Request("chkSentaku"),", ")
	
	for xIdx = 0 to ubound(xEigyosyo)
	
		'INSERT
		xSql = "INSERT INTO WM_FTP出荷ﾃﾞｰﾀ更新営業所設定("
		xSql = xSql & "  SESSIONID"
		xSql = xSql & " ,作成日時"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,仕入先CD"
		xSql = xSql & " ,営業所CD"
		xSql = xSql & " ) VALUES ("
		xSql = xSql & "  '" & Session.sessionID & "'"
		xSql = xSql & " ,'" & agstrWkTime & "'"
		xSql = xSql & " ," & aglngKigyoCd
		xSql = xSql & " ," & Session("WK_ComCD")
		xSql = xSql & " ," & xEigyosyo(xIdx)
		xSql = xSql & " ) "
	
		objConn.EXECUTE xSql,xRcdCount
		If Err=0 Then
		Else
			'エラー
			asHTMLComment(xSql)
			Call csOutputLogTxt(err.number, "afWorkUpdate(meisai_pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
			Call asDisplayMsg(1004)
			Exit Function
		End If
		
		If trim(xEigyosyo(xIdx)) = "9999" then
			Exit For
		End if
	
	Next	
	
	afWorkUpdate = True
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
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
