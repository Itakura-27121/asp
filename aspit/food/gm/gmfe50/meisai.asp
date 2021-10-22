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
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索結果データ
	Dim agblnResultFlg			'検索結果フラグ
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim aglngKigyoCd	   		'引継企業コード		
	Dim agstrKigyoCd  			'企業CD リストフレーム部
	Dim agstrKigyoNM  			'企業略称 リストフレーム部
	Dim agstrCodeFrom			'摘要コードfrom リストフレーム部
	Dim agstrCodeTo				'摘要コードto リストフレーム部
	Dim agstrName  				'摘要名称 リストフレーム部
	Dim agstrMongon   			'摘要文言 リストフレーム部
	Dim agintTekiyoKubun        '摘要区分 リストフレーム部
	Dim agstrTekiyoCD			'摘要コード 更新用
	Dim agstrTekiyoNM			'摘要名称 更新用
	Dim agstrTekiyoMongon		'摘要文言 更新用
	
	Dim xIdx                    'カウンタ
	Dim agintPhase				'フェイズ（登録／更新／複写）
	Dim strKoumoku              '項目名


	'項目名を設定
	If  Session("wk_ComType") = 2 Then
	'仕入先にて
		strKoumoku="企業名"
	Else
	'企業にて
		strKoumoku="仕入先名"
	End If

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{
	frmIchiran.submit();		
	return true;
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

//検索条件データ設定
function afUpdateSet(xUpFlg){
	if (xUpFlg == 1) {
		document.frmSyusei.hidKigyoNM.value = "<% = Request("hidKigyoNM") %>"  //企業略称 リストフレーム部
		document.frmSyusei.hidCodeFrom.value ="<% = Request("hidCodeFrom") %>" //摘要CD リストフレーム部
		document.frmSyusei.hidCodeTo.value = "<% = Request("hidCodeTo") %>"    //摘要CD リストフレーム部
		document.frmSyusei.hidName.value = "<% = Replace(Request("hidName"), "\", "\\") %>" //摘要名称 リストフレーム部
		document.frmSyusei.hidMongonL.value ="<% = Replace(Request("hidMongon"), "\", "\\") %>" //摘要文言 リストフレーム部
		document.frmSyusei.hidTekiyoKubun.value ="<% = Request("hidTekiyoKubun") %>"  //摘要区分
	}else{
		document.frmSyusei.hidKigyoNM.value = "<% = Request("hidKigyoNM") %>"  //企業略称 リストフレーム部
		document.frmSyusei.hidCodeFrom.value ="<% = Request("txtCodeFrom") %>" //摘要CD リストフレーム部
		document.frmSyusei.hidCodeTo.value = "<% = Request("txtCodeTo") %>"    //摘要CD リストフレーム部
		document.frmSyusei.hidName.value = "<% = Replace(Request("txtName"), "\", "\\") %>" //摘要名称 リストフレーム部
		document.frmSyusei.hidMongonL.value ="<% = Replace(Request("txtMongon"), "\", "\\") %>"    //摘要文言 リストフレーム部
		document.frmSyusei.hidTekiyoKubun.value ="<% = Request("hidTekiyoKubun") %>"  //摘要区分
	}
}

//入力画面表示用
function showUpdate(xKigyo,xTekiyouKubun,xIndex)
{
	//リンククリックデータ
	document.frmSyusei.hidKigyoCD.value = xKigyo;                    //企業CD
	document.frmSyusei.hidTekiyoCD.value = wkKigyoMTbl[0][xIndex];   //摘要CD
	document.frmSyusei.hidTekiyoNM.value = wkKigyoMTbl[1][xIndex];   //摘要名称
	document.frmSyusei.hidMongon.value = wkKigyoMTbl[2][xIndex];     //摘要文言
	document.frmSyusei.hidPhase.value = "2";                         //フェーズ：更新
	document.frmSyusei.hidTekiyoKubun.value = xTekiyouKubun;         //摘要区分
	
	document.frmSyusei.submit();
}

//-->
</script>
</head>
<%
	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継ﾕｰｻﾞID
	agstrUserId = Session("LogonID")
	'フェーズ
	agintPhase	= cint(Request("hidPhase"))
	'引継企業コード
	aglngKigyoCd = Session("wk_ComCD")
	
	If Request("hidUpFlg") = "1" Then
		'リスト部企業CD
		agstrKigyoCd = Request("hidKigyoCD")
		'リスト部企業略称
		agstrKigyoNM = Request("hidKigyoNM")
		'リスト摘要CD
		agstrCodeFrom = Request("hidCodeFrom")
		agstrCodeTo = Request("hidCodeTo")
		'リスト摘要名称
		agstrName = Request("hidName")
		'リスト摘要文言
		agstrMongon = Request("hidMongonL")
		'リスト摘要区分
		agintTekiyoKubun = Request("hidTekiyoKubun")
		'更新データ／摘要CD
		agstrTekiyoCD = Request("txtTekiyoCD")
		'更新データ／摘要名称
		agstrTekiyoNM = Request("txtTekiyoNM")
		'更新データ／摘要文言
		agstrTekiyoMongon = Request("txtMongon")	
	Else
		'リスト部企業CD
		agstrKigyoCd = Request("selKigyo")
		'リスト部企業略称
		agstrKigyoNM = Request("hidKigyoNM")
		'リスト摘要CD
		agstrCodeFrom = Request("txtCodeFrom")
		agstrCodeTo = Request("txtCodeTo")
		'リスト摘要名称
		agstrName = Request("txtName")
		'リスト摘要文言
		agstrMongon = Request("txtMongon")
		'リスト摘要区分
		agintTekiyoKubun = Request("hidTekiyoKubun")
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(900)
		Exit Sub
	End If
	
	select case Request("hidUpFlg")
	'更新があったとき
	case "1"
		If (Request("hidUpdPhase")=4) Then
			'データ更新
			If (afCopy=false) Then
				exit sub
			End If
			'明細表示
			Call asMeisaiHTML(1)
		Else
			'データ更新
			If (afUpdate=false) Then
				exit sub
			End If
			'明細表示
			Call asMeisaiHTML(0)
		End If
	'初期表示、更新がない場合
	case else
		'明細表示
		Call asMeisaiHTML(0)
	end select
	
%>
	<script Language="JavaScript">
	<!--
		afUpdateSet(<% = Request("hidUpFlg")%>);
	-->
	</script>
<%
	
	'DB接続解除
	Call cfCloseDatabase

End sub
%>

<%
Sub asMeisaiHTML(xMsgFlg)
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: xMsgFlg:更新終了メッセージフラグ(1:メッセージ有)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************

	'SQL文作成
	xStr = " SELECT 摘要CD,摘要名称,摘要文言 "
	xStr = xStr & " FROM M_摘要名称 "
	xStr = xStr & afSqlWHERE()
	xStr = xStr & " ORDER BY 摘要CD "
	
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr, aglngTotalData, agstrTblData, false)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 ※新規登録のみ可能
		Call asNoneHTML
		exit sub
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe50")
		Call asDisplayMsg(1000)
		exit sub
	case else
	'HTML文作成
		Call asEditHTML(xMsgFlg)
	end select

End sub
%>

<%
Sub asEditHTML(xMsgFlg)
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: xMsgFlg:更新終了メッセージフラグ(1:メッセージ有)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
'HTML作成
Dim xMeisho
Dim xMongon

Dim xWidth1
Dim xWidth2
    If CStr(agintTekiyoKubun) = "3" Then
        xWidth1 = 768
        xWidth2 = 750
    Else
        xWidth1 = 333
        xWidth2 = 315
    End If
%>
<body onload="javascript:parent.fraCommand.asMKHTML_Update();">
<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
<center>
	<br>
	<table height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="left"><font color="white"><% = strKoumoku%></font></td>
			<td nowrap ALIGN="left"><% = agstrKigyoNM %></td>
		</tr>
		<tr>
			<td nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="left"><font color="white">摘要区分</font></td>
			<%If CStr(agintTekiyoKubun) = "3" Then%>
				<td nowrap width="300px" ALIGN="left">コード＋文言</td>
			<%Else%>
				<td nowrap width="300px" ALIGN="left">コードのみ</td>
			<%End If%>
		</tr>
	</table>
	<p>
    <div style="width: <% = xWidth1 %>px;">
        <table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" style="width: <% = xWidth2 %>px;">
        <tr>
            <td style="background-color: <% = MASTER_TABLE_TITLE %>; text-align: center; white-space: nowrap; width: 50px;"><font color="white">摘要CD</font></td>
            <td style="background-color: <% = MASTER_TABLE_TITLE %>; text-align: center; white-space: nowrap;"><font color="white">摘要名称</font></td>
            <% If CStr(agintTekiyoKubun) = "3" Then %>
            <td style="background-color: <% = MASTER_TABLE_TITLE %>; text-align: center; white-space: nowrap; width: 430px;"><font color="white">摘要文言</font></td>
            <% End If %>
        </tr>
        </table>
        <div style="width: <% = xWidth1 %>px; height: calc(100% - 110px); overflow-x:hidden; overflow-y:auto;">
            <%'{データテーブル}開始%>
            <table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" style="width: <% = xWidth2 %>px;">
            <% For xIdx=0 To aglngTotalData - 1 %>
            <tr>
                <td style="text-align: right; white-space: nowrap; width: 50px;"><%'摘要CD'%>
                    <% If CStr(agintPhase) = "3" Then %>
                    <span><% = agstrTblData(0,xIdx) %></span>
                    <% Else %>
                    <a href="javascript:showUpdate('<% = agstrKigyoCd %>','<% = agintTekiyoKubun %>',<% = xIdx %>);"><% = agstrTblData(0,xIdx) %></a>
                    <% End If %>
                </td>
                <td style="text-align: left; white-space: nowrap;"><%'摘要名称'%>
                    <% If agstrTblData(1,xIdx) = "" Then %>
                    &nbsp;
                    <% Else %>
                    <span><% = agstrTblData(1,xIdx) %></span>
                    <% End If %>
                </td>
                <% If CStr(agintTekiyoKubun) = "3" Then %>
                <td style="text-align: left; white-space: nowrap; width: 430px;"><%'摘要文言'%>
                    <% If agstrTblData(2,xIdx) = "" Then %>
                    &nbsp;
                    <% Else %>
                    <span><% = agstrTblData(2,xIdx) %></span>
                    <% End If %>
                </td>
                <% End If %>
            </tr>
            <% Next %>
            </table>
            <%'{データテーブル}終了%>
        </div>
    </div>
	
	<script Language="JavaScript">
	<!--
		wkKigyoMTbl = new Array;
		for (i=0;i < 3;i++){wkKigyoMTbl[i] = new Array;}
		<%for xIdx=0 to aglngTotalData - 1 %>
			wkKigyoMTbl[0][<%=xIdx%>] = "<% = agstrTblData(0,xIdx) %>"; //摘要CD
			wkKigyoMTbl[1][<%=xIdx%>] = "<% = Replace(agstrTblData(1,xIdx),"\","\\") %>"; //摘要名称
			wkKigyoMTbl[2][<%=xIdx%>] = "<% = Replace(agstrTblData(2,xIdx),"\","\\") %>"; //摘要文言
		<%next%>
	-->
	</script>
</center>
</form>
<%
	'入力部用Form作成
	call asMKHTML_Syusei(0)
%>
	
</body>
</html>

<%
	If xMsgFlg = 1 Then
%>
		<script Language="JavaScript">
		<!--
			alert("複写されました");
		//-->
		</script>
<%
	End If
end sub
%>

<%
Sub asNoneHTML()
'************************************************************************
'*  関数名　　: Sub asNoneHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
%>
	<body onload="javascript:parent.fraCommand.asMKHTML_Update();">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<center>
		<br>
		<table height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="left"><font color="white"><% = strKoumoku%></font></td>
				<td nowrap ALIGN="left"><% = agstrKigyoNM %></td>
			</tr>
			<tr>
				<td nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="left"><font color="white">摘要区分</font></td>
				<%If CStr(agintTekiyoKubun) = "3" Then%>
					<td nowrap width="300px" ALIGN="left">コード＋文言</td>
				<%Else%>
					<td nowrap width="300px" ALIGN="left">コードのみ</td>
				<%End If%>
			</tr>
		</table>
		<p>
		<table height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap width="50px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要CD</font></td>
				<td nowrap width="220px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要名称</font></td>
				<%If CStr(agintTekiyoKubun) = "3" Then%>
					<td nowrap width="430px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要文言</font></td>
				<%End If%>			
			</tr>
		</table>
		</center>
	</form>
<%
		'入力部用Form作成
		call asMKHTML_Syusei(0)
%>
	</body>
	</html>
<%
end sub
%>

<%
Sub asMKHTML_Syusei(xMsgCd)
%>
	<form action="update.asp" method="post" name="frmSyusei" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidKigyoCD" value="">  
		<input type="hidden" name="hidTekiyoCD" value="">  
		<input type="hidden" name="hidTekiyoNM" value="">
		<input type="hidden" name="hidMongon" value="">
		<input type="hidden" name="hidTekiyoKubun" value="">
		<input type="hidden" name="hidPhase" value="<% = agintPhase%>">
		<input type="hidden" name="hidKigyoNM" value="<% = agstrKigyoNM%>">  
		<input type="hidden" name="hidCodeFrom" value="">  
		<input type="hidden" name="hidCodeTo" value="">
		<input type="hidden" name="hidName" value="">
		<input type="hidden" name="hidMongonL" value="">
	</form>
	
	<script Language="JavaScript">
	<!--
	//摘要区分をhiddenに設定
	parent.fraCommand.document.frmSend.hidTekiyoKubun.value="<% = agintTekiyoKubun %>";
	-->
	</script>
<%
end sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 登録/更新/削除処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/05/25 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim apintUpdPhase				'登録/更新/削除
Dim xSql		            	'SQL文
Dim xRcdCount		            'レコード数(OUT)
Dim xMsgNo		            	'メッセージ番号
Dim xDataCount                  'データ有無
	
	afUpdate = False
	
	'Request変数取得
	apintUpdPhase = Request("hidUpdPhase")
	
	objConn.BeginTrans	'トランザクション開始
	
	Select Case apintUpdPhase
	Case 1 '登録
		'既に登録されている摘要CDは登録不可
		xSql = " SELECT count(*) "
		xSql = xSql & " FROM M_摘要名称 "
		If  Session("wk_ComType") = 2 Then
			'仕入先にてログイン
			xSql = xSql & "WHERE 企業CD=" & agstrKigyoCd
			xSql = xSql & " AND 仕入先CD=" & aglngKigyoCd
		Else
			'企業にてログイン
			xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd
			xSql = xSql & " AND 仕入先CD=" & agstrKigyoCd
		End If
		xSql = xSql & " AND 摘要CD=" & agstrTekiyoCD
		
		select case cfGetSearchData(xSql,xDataCount,false)
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
			Call asDisplayMsg(100)
			exit function
		end select
		
		If xDataCount = 0 Then
			'登録処理開始
			xSql = "INSERT INTO M_摘要名称"
			xSql = xSql & " VALUES("
			If  Session("wk_ComType") = 2 Then
				'仕入先にてログイン
				xSql = xSql & agstrKigyoCd
				xSql = xSql & "," & aglngKigyoCd
			Else
				'企業にてログイン
				xSql = xSql & aglngKigyoCd
				xSql = xSql & "," & agstrKigyoCd
			End If
			xSql = xSql & "," & agstrTekiyoCD
			xSql = xSql & ",'" & agstrTekiyoNM & "'"
			xSql = xSql & ",'" & agstrTekiyoMongon & "'"
			xSql = xSql & ",'" & agstrUserId & "'"
			xSql = xSql & ",'" & cfSetDateTime() & "')"
		
			xMsgNo=100
			
		Else
			Call asDisplayMsg(500)
			objConn.RollbackTrans 'ロールバック
			exit function
		End If
		
	Case 2 '更新
		'M_発注締時間をチェック(他ユーザからの同時期登録確認)
		xSql = " SELECT count(*) FROM M_摘要名称 "
		If  Session("wk_ComType") = 2 Then
			'仕入先にてログイン
			xSql = xSql & "WHERE 企業CD=" & agstrKigyoCd
			xSql = xSql & " AND 仕入先CD=" & aglngKigyoCd
		Else
			'企業にてログイン
			xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd
			xSql = xSql & " AND 仕入先CD=" & agstrKigyoCd
		End If
		xSql = xSql & " AND 摘要CD=" & agstrTekiyoCD
		select case cfGetSearchData(xSql,xDataCount,false)
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
			Call asDisplayMsg(100)
			exit function
		end select
	
		If xDataCount <> 0 Then
			'更新処理開始
			xSql = "UPDATE M_摘要名称 SET"
			xSql = xSql & " 摘要名称='" & agstrTekiyoNM & "'"
			xSql = xSql & ",摘要文言='" & agstrTekiyoMongon & "'"
			xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
			xSql = xSql & ",更新日付='" & cfSetDateTime() & "'"
			xSql = xSql & " "
			If  Session("wk_ComType") = 2 Then
				'仕入先にてログイン
				xSql = xSql & "WHERE 企業CD=" & agstrKigyoCd
				xSql = xSql & " AND 仕入先CD=" & aglngKigyoCd
			Else
				'企業にてログイン
				xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql & " AND 仕入先CD=" & agstrKigyoCd
			End If
			xSql = xSql & " AND 摘要CD=" & agstrTekiyoCD
		
			xMsgNo=200
			
		Else
			Call asDisplayMsg(3001)
			objConn.RollbackTrans 'ロールバック
			exit function
		End If
		
	Case 3 '削除
		'削除処理開始
		xSql = "DELETE FROM M_摘要名称"
		xSql = xSql & " "
		If  Session("wk_ComType") = 2 Then
			'仕入先にてログイン
			xSql = xSql & "WHERE 企業CD=" & agstrKigyoCd
			xSql = xSql & " AND 仕入先CD=" & aglngKigyoCd
		Else
			'企業にてログイン
			xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd
			xSql = xSql & " AND 仕入先CD=" & agstrKigyoCd
		End If
		xSql = xSql & " AND 摘要CD=" & agstrTekiyoCD
		
		xMsgNo=300
	
	End Select
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
		Call csInsLog(1,xSql,0,Err.number,Err.description,False)
		Call asDisplayMsg(xMsgNo)
		
		objConn.RollbackTrans 'ロールバック
		exit function
		
	End If
	
	objConn.CommitTrans 'コミット
	
	afUpdate = true
	
end function
%>

<%
function afCopy()
'************************************************************************
'*  関数名　　: function afCopy()
'*  版数　　　: 001
'*  機能概要　: 複写処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/05/28 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim xSql		            	'SQL文
Dim xRcdCount		            'レコード数(OUT)
	
	afCopy = False
	
	objConn.BeginTrans	'トランザクション開始
	
	'現データ削除
	xSql = "DELETE FROM M_摘要名称"
	xSql = xSql & " "
	If  Session("wk_ComType") = 2 Then
		'仕入先にてログイン
		xSql = xSql & "WHERE 企業CD=" & Request("selKigyo")
		xSql = xSql & " AND 仕入先CD=" & aglngKigyoCd
	Else
		'企業にてログイン
		xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 仕入先CD=" & Request("selKigyo")
	End If
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
		
			'複写開始
			xSql = "INSERT INTO M_摘要名称"
			xSql = xSql & " SELECT "
			If  Session("wk_ComType") = 2 Then
				'仕入先にてログイン
				xSql = xSql & Request("selKigyo")
				xSql = xSql & "," & aglngKigyoCd
			Else
				'企業にてログイン
				xSql = xSql & aglngKigyoCd
				xSql = xSql & "," & Request("selKigyo")
			End If
			xSql = xSql & ",摘要CD,摘要名称,摘要文言 "
			xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "'"
			xSql = xSql & " FROM M_摘要名称 "
			xSql = xSql & afSqlWHERE()
			
			objConn.EXECUTE xSql,xRcdCount
			If Err=0 Then
				'成功
				Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
			Else
				'エラー
				Call csOutputLogTxt(err.number, "afCopy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
				Call csInsLog(1,xSql,0,Err.number,Err.description,False)
				Call asDisplayMsg(400)
				
				objConn.RollbackTrans 'ロールバック
				exit function
				
			End If
					
	Else
		'エラー
		Call csOutputLogTxt(err.number, "afCopy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
		Call csInsLog(1,xSql,0,Err.number,Err.description,False)
		Call asDisplayMsg(400)
		
		objConn.RollbackTrans 'ロールバック
		exit function
		
	End If
	
	objConn.CommitTrans 'コミット

	afCopy = true
	
end function
%>

<%
Function afSqlWHERE()
'************************************************************************
'*  関数名　　: function afSqlWHERE()
'*  版数　　　: 001
'*  機能概要　: WHERE文作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/05/28 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim xWhere

	afSqlWHERE=""

	If  Session("wk_ComType") = 2 Then
	'仕入先にてログイン
		xWhere = xWhere & " WHERE 企業CD= " & agstrKigyoCd
		xWhere = xWhere & " AND 仕入先CD= " & aglngKigyoCd
	Else
	'企業にてログイン
		xWhere = xWhere & " WHERE 企業CD= " & aglngKigyoCd
		xWhere = xWhere & " AND 仕入先CD= " & agstrKigyoCd
	End If

	If CStr(agstrCodeFrom) <> "" Then
		' 摘要コードFROMが入力されている場合
		xWhere = xWhere & " AND 摘要CD >= " & agstrCodeFrom
	End If
	If CStr(agstrCodeTo) <> "" Then
		' 摘要コードTOが入力されている場合
		xWhere = xWhere & " AND 摘要CD <= " & agstrCodeTo
	End If
	If CStr(agstrName) <> "" Then
		' 摘要名称が入力されている場合
		xWhere = xWhere & " AND 摘要名称 LIKE '%" & agstrName & "%'"
	End If
	If CStr(agstrMongon) <> "" and CStr(agintTekiyoKubun)="3" Then
		' 摘要文言が入力されている場合
		xWhere = xWhere & " AND 摘要文言 LIKE '%" & agstrMongon & "%'"
	End If
		
	afSqlWHERE = xWhere

End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<%If apintMsgCd = 500 Then%>
<body onload="parent.fraCommand.afDisabledOff();">
<%Else%>
<body onload="afRedraw_fraUpdate();parent.fraCommand.afDisabledOff();">
<%End If%>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
<%
	'入力部用Form作成
	call asMKHTML_Syusei(apintMsgCd)
%>
</body>
</html>
<%
End Sub
%>

<%
Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'************************************************************************
	Select Case apintMsgCd
	Case 100
		afGetMessage = "登録に失敗しました"
	Case 200
		afGetMessage = "更新に失敗しました"
	Case 300
		afGetMessage = "削除に失敗しました"
	Case 400
		afGetMessage = "複写に失敗しました"
	Case 500
		afGetMessage = "登録エラー：既に使用されている摘要コードです"
	Case 99
		afGetMessage = "不正データです。"
	Case 900
		afGetMessage = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>