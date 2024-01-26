<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　　: body.asp
'*  機能概要　　　: 検索結果を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 14.3.28 新規作成 by 森川
'*                : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<%= SUBWIN_STYLESHEET %>">
</head>

<%
Dim apstrTblData()		'検索結果データ
Dim apintRcdNum			'レコードナンバー
Dim aplngTblCount		'検索データ総数
Dim apintResultFlg      '検索結果フラグ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
'************************************************************************
'*  関数名　　　: Sub asEditDefault()
'*  機能概要　　: デフォルト画面の表示
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
	<body>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asEditTable()
'************************************************************************
'*  関数名　　　: Sub asEditTable()
'*  機能概要　　: 検索開始
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'*              : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
Dim xKigyo_From	    '検索条件(企業FROM)
Dim xKigyo_To		'検索条件(企業TO)
Dim xKigyo_Nm		'検索条件(企業名称)
Dim xSql			'SQL文格納変数
Dim xblnIsChoai     '帳合先ユーザフラグ

	If Request("txtFrom") = "" Then
		xKigyo_From = 0
	Else
		xKigyo_From = CCur(Request("txtFrom"))
	End If

	If Request("txtTo") = "" Then
		xKigyo_To = 99999999
	Else
		xKigyo_To = CCur(Request("txtTo"))
	End If
	
	If Request("txtKana") = "" Then
		xKigyo_Nm = ""
	Else
		xKigyo_Nm = Request("txtKana")
	End If

    If Request("isChoai") = "1" Then
        xblnIsChoai = True
    Else
        xblnIsChoai = False
    End If

    'SQL文
    If xblnIsChoai Then
        xSql = xSql & " SELECT DISTINCT"
        xSql = xSql & "     M_企業.企業CD"
        xSql = xSql & "     , M_企業.企業略称"
        xSql = xSql & " FROM"
        xSql = xSql & "     M_企業"
        xSql = xSql & "     INNER JOIN M_企業仕入先"
        xSql = xSql & "         ON M_企業.企業CD = M_企業仕入先.企業CD"
        xSql = xSql & "     INNER JOIN M_ﾄｰﾎｰ取引帳合先店舗関連"
        xSql = xSql & "         ON M_企業仕入先.企業CD = M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
        xSql = xSql & "         AND M_企業仕入先.仕入先CD = M_ﾄｰﾎｰ取引帳合先店舗関連.メーカー仕入先CD"
        xSql = xSql & " WHERE"
        xSql = xSql & "     M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & Session("wk_ComCD") 
    	xSql = xSql & "     AND M_企業仕入先.企業CD BETWEEN " & xKigyo_From & " AND " & xKigyo_To
	    If xKigyo_Nm <> "" Then
		    xSql = xSql & " AND M_企業.企業略称 LIKE '%" & xKigyo_Nm & "%'"
	    End If
        xSql = xSql & " ORDER BY M_企業.企業CD"
    Else
	    xSql = "SELECT"
	    xSql = xSql & " M_企業仕入先.企業CD"
	    xSql = xSql & ",M_企業.企業略称"
	    xSql = xSql & "  FROM M_企業 "
	    xSql = xSql & "  INNER JOIN M_企業仕入先 "
	    xSql = xSql & " ON M_企業.企業CD = M_企業仕入先.企業CD"
	    xSql = xSql & " WHERE M_企業仕入先.仕入先CD=" & Session("wk_ComCD") 
	    xSql = xSql & " AND M_企業仕入先.企業CD BETWEEN " & xKigyo_From & " AND " & xKigyo_To
	    If xKigyo_Nm <> "" Then
		    xSql = xSql & " AND M_企業.企業略称 LIKE '%" & xKigyo_Nm & "%'"
	    End If
	    xSql = xSql & " ORDER BY M_企業.企業CD"
    End If
	
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),apintRcdNum,aplngTblCount,apstrTblData,true)
	
	Select Case apintResultFlg
		Case SQL_DATA_NONE
		'データ無し処理
			Call asNullHTML()
		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asDelHTML()
		Case SQL_NG
		'DBエラー時の処理
			Call asErrorHTML()
		Case Else
		'HTML文作成
			Call asEditHTML()
	End Select

End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　　: Sub asEditHTML()
'*  機能概要　　: 検索データ表示HTML文作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
	'HTML作成%>

	<body onload="asSelectedToChecked();">
<%	'ページ判定処理
	Select Case apintResultFlg
		Case BUTTON_NONE
		'初回検索時,残りデータ無しの処理
			'検索結果データ表示
			Call asKekkaTbl()%>
			</body>
			</html>
<%		Case BUTTON_BACK
		'最後のページのときの処理%>
			<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
				<tr>
					<td nowrap align=center height="27px" valign="top">
						<input type="button" value="前のデータ" name="btnPrev" onclick="movePrev();">
					</td>
					<td nowrap align=center height=27px valign=top>
						<input type="button" value="次のデータ" name="btnNext" disabled>
					</td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()
			Call asEditMovePage()%>
			</body>
			</html>
<%		Case BUTTON_BOTH
		'途中のページのときの処理%>
			<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
				<tr>
					<td nowrap align=center height="27px" valign="top">
						<input type="button" value="前のデータ" name="btnPrev" onclick="movePrev();">
					</td>
					<td nowrap align=center height=27px valign=top>
						<input type="button" value="次のデータ" name="btnNext" onclick="moveNext();">
					</td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()
			Call asEditMovePage()%>
			</body>
			</html>
<%		Case BUTTON_NEXT%>
			<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
				<tr>
					<td nowrap align=center height="27px" valign="top">
						<input type="button" value="前のデータ" name="btnPrev" disabled>
					</td>
					<td nowrap align=center height=27px valign=top>
						<input type="button" value="次のデータ" name="btnNext" onclick="moveNext();">
					</td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()
			Call asEditMovePage()%>
			</body>
			</html>
<%	End Select %>

<script language="JavaScript">
<!--

//前のデータ
function movePrev() {
	document.frmPageMove.hidKensakuHoukou.value=2;
	document.frmPageMove.submit();
}
//次のデータ
function moveNext() {
	document.frmPageMove.hidKensakuHoukou.value=1;
	document.frmPageMove.submit();
}

//読込時処理(呼び出し元で選択済を、明細チェックに反映)
function asSelectedToChecked(){

var jIdx;
var jIdx2;
var jSelectedVal = [];
var jCheckVal;

	//選択されている企業CDを配列に取得
	if (parent.opener.document.<%= Request.QueryString("selKigyo") %>.length > 1){
		for (jIdx=0; jIdx<parent.opener.document.<%= Request.QueryString("selKigyo") %>.length; jIdx++){
			if ( parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].selected==true ){
				jSelectedVal[jSelectedVal.length] = parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].value;
			}
		}
	}else{
		if (parent.opener.document.<%= Request.QueryString("selKigyo") %>.selected==true){
			jSelectedVal.push = parent.opener.document.<%= Request.QueryString("selKigyo") %>.value;
		}
	}

	if (document.frmBody.chkSentaku.length > 1){
	//明細チェック複数存在時
		for (jIdx=0; jIdx<document.frmBody.chkSentaku.length; jIdx++){
			//選択されている企業CDと一致しているかチェック
			jCheckVal = document.frmBody.chkSentaku[jIdx].value;
			for (jIdx2=0; jIdx2<jSelectedVal.length; jIdx2++){
				if (jCheckVal==jSelectedVal[jIdx2]){
					document.frmBody.chkSentaku[jIdx].checked = true;
					break;
				}
			}
		}
	}else{
	//明細チェック単一のみ
		//選択されている企業CDと一致しているかチェック
		jCheckVal = document.frmBody.chkSentaku.value;
		for (jIdx2=0; jIdx2<jSelectedVal.length; jIdx2++){
			if (jCheckVal==jSelectedVal[jIdx2]){
				document.frmBody.chkSentaku.checked = true;
				break;
			}
		}
	}
}

//全選択・全選択解除
function asAllCheckedAndCancel(vCheckFlag){

	if (document.frmBody.chkSentaku.length > 1){
	//明細チェック複数存在時
		for (jIdx=0; jIdx<document.frmBody.chkSentaku.length; jIdx++){
			document.frmBody.chkSentaku[jIdx].checked = vCheckFlag;
			fncSetValue(document.frmBody.chkSentaku[jIdx].value, document.frmBody.hidShiireNm[jIdx].value, vCheckFlag);
		}
	}else{
	//明細チェック単一のみ
		document.frmBody.chkSentaku.checked = vCheckFlag;
		fncSetValue(document.frmBody.chkSentaku.value, document.frmBody.hidShiireNm.value, vCheckFlag);
	}
}

//呼び出し元設定
function fncSetValue(vKigyoCd, vKigyoNm, vCheckFlg){
	
	if (parent.opener.document.<%= Request.QueryString("selKigyo") %>.length > 1){
	//企業リストが複数存在
		if (vCheckFlg==true && (parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].value=='NOSELECT' || parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].value=='0') ){
		//リストに「選択無し」が存在する場合、「選択無し」のselectedをfalseに。
			parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].selected = false;
		}
	}

<%
	'選択企業コードと等しい企業コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>
	var jIdx
	var jMatchFlg = false;	//選択マッチフラグ
	var jSelChkFlg = false;	//リスト中に選択されているものがあるか[true:一つでも選択されている]

	for (jIdx=0; jIdx<parent.opener.document.<%= Request.QueryString("selKigyo") %>.length; jIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if ( vKigyoCd == parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].value ){
			parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].selected = vCheckFlg;
			jMatchFlg = true;
			break;
		}
	}

	for (jIdx=0; jIdx<parent.opener.document.<%= Request.QueryString("selKigyo") %>.length; jIdx++){
		//選択されているかチェック
		if ( parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].selected==true ){
			jSelChkFlg = true;
		}
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (jMatchFlg == false){
		parent.opener.document.<%= Request.QueryString("selKigyo") %>.length = jIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].value = vKigyoCd;
	    parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].text  = vKigyoNm;
		parent.opener.document.<%= Request.QueryString("selKigyo") %>[jIdx].selected = true;
		//リスト中選択フラグをセット
		jSelChkFlg = true;
	}

	//チェック済がない場合、「選択なし」を選択
	if (jSelChkFlg==false){
		if (parent.opener.document.<%= Request.QueryString("selKigyo") %>.length > 1){
			if (parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].value=='NOSELECT' || parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].value=='0'){
				parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].selected = true;
			}
		}
	}
	
	//選択企業に合わせて対象日をセット
	parent.opener.afSet_FromTo();
}


//-->
</script>

<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　　: Sub asEditHTML()
'*  機能概要　　: 検索結果のテーブルHTML文作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
Dim xIdx
Dim xPage
Dim xPageMax

	' 現在ページ
	xPage = apintRcdNum / CInt(Request("selHyoujiKensuList")) + 1
	' 総ページ数
	xPageMax = (aplngTblCount + CInt(Request("selHyoujiKensuList")) - 1) \ CInt(Request("selHyoujiKensuList"))
%>
	<form action="body.asp" method="post" name="frmBody" target="fraBody" onsubmit="return false();">
	<%'■全選択・選択解除ボタン■%>
	<table width="280px">
	<tr>
		<td align="left">&nbsp;&nbsp;&nbsp;
			<input type="button" value="全選択"   style="width: 70px" name="btnChkAll"  onclick="asAllCheckedAndCancel(true);">
			<input type="button" value="選択解除" style="width: 70px" name="btnChkNone" onclick="asAllCheckedAndCancel(false);">
		</td>
	</tr>
	</table>
	<%'■件数■%>
	<table width="280px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
			<font color=white>
				件数：<strong><% = aplngTblCount %></strong>件 &nbsp;
				（<%=xPage %>／<%=xPageMax %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<%'■企業データ■%>
	<table width="280px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>"
	bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="30px"  height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color=white>&nbsp;</font></td>
			<td width="55px"  height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color=white>コード</font></td>
			<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color=white>企業略称</font></td>
		</tr>
		<input type="hidden" name="hidFunc" value="<%= Request.QueryString("apstrFunc") %>">
<%	xIdx = 0
	Do Until xIdx> Ubound(apstrTblData,2) %>
		<tr bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<%'チェックボックス%>
			<td width="5%" align="center">
				<input name="chkSentaku" type="checkbox" value="<%= apstrTblData(0,xIdx) %>"
				 onclick="fncSetValue('<%= apstrTblData(0,xIdx) %>','<%= apstrTblData(1,xIdx) %>',this.checked)">
			</td>
			<%'企業CD%>
			<td width=55px align=right><%= apstrTblData(0,xIdx) %></td>
			<%'企業略称%>
			<td width=200px><label><%= cfSetSpace(apstrTblData(1,xIdx)) %></label></td>
			<input type="hidden" name="hidShiireNm" value="<%= apstrTblData(1,xIdx) %>">
		</tr>
<%		xIdx = xIdx + 1
	Loop%>
	</table>
	</form>
<%
End Sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　　: Sub asNullHTML()
'*  機能概要　　: 検索データ無し時のHTML文作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
	<body>
	<center>
	<strong><font color=red>検索データはありませんでした</font></strong>
	<p>
	</center>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　　: Sub asDelHTML()
'*  機能概要　　: ユーザからのデータ削除時の処理
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
	<body>
	<center>
	<strong><font color=red>ユーザによりデータが削除されています。<br>検索をやり直してください。</font></strong>
	<p>
	</center>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　　: Sub asErrorHTML()
'*  機能概要　　: DBエラー時のHTML文作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asEditMovePage()
'************************************************************************
'*  関数名　　　: Sub asEditNext()
'*  機能概要　　: 前のデータ/次のデータボタン表示時のHTML文作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
	<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="frmPageMove" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou"   value=1>
		<input type="hidden" name="hidRcdNumber"       value="<%= apintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom"            value="<%= Request("txtFrom") %>">
		<input type="hidden" name="txtTo"              value="<%= Request("txtTo") %>">
		<input type="hidden" name="txtKana"            value="<%= Request("txtKana") %>">
	</form>
<%
End Sub
%>