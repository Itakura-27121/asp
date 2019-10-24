<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : update.asp
'*  版数            : 001
'*  機能概要        : 登録画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//登録前チェック(更新ボタン押下時)
function afAddDateChk()
{
	//必須チェック(txtTekiyoCD)
	if (document.frmUpdate.txtTekiyoCD.value.length == 0){
		alert("摘要コードを入力してください");
		document.frmUpdate.txtTekiyoCD.focus();
		return false;
	}
	
	//ブランクチェック(txtTekiyoCD)
	<% csIsBlank "document.frmUpdate.txtTekiyoCD","摘要コード" %>
	//全角から半角へ変換(txtTekiyoCD)
	<% csToHankaku "document.frmUpdate.txtTekiyoCD" %>
	//数値チェック(txtTekiyoCD)
	<% csIsCode "document.frmUpdate.txtTekiyoCD" %>

	//文字数チェック(txtTekiyoNM)
	<% csChkSQL "document.frmUpdate.txtTekiyoNM" %>
	<% csChkLength "document.frmUpdate.txtTekiyoNM",30 %>	
	//ブランクチェック(txtTekiyoNM)
	<% csIsBlank "document.frmUpdate.txtTekiyoNM","摘要名称" %>
	//必須チェック(txtTekiyoNM)
	if (document.frmUpdate.txtTekiyoNM.value.length == 0){
		alert("摘要名称を入力してください");
		document.frmUpdate.txtTekiyoNM.focus();
		return false;
	}
	
	//文字数チェック(txtMongon)
	<% csChkSQL "document.frmUpdate.txtMongon" %>
	<% csChkLength "document.frmUpdate.txtMongon",60 %>	

	afSetDate('frmUpdate');
	
	return true;
}

//検索条件データ設定
function afSetDate(xFrm){

	document[xFrm].hidCodeFrom.value = parent.fraMeisai.document.frmSyusei.hidCodeFrom.value //摘要CD リストフレーム部
	document[xFrm].hidCodeTo.value = parent.fraMeisai.document.frmSyusei.hidCodeTo.value //摘要CD リストフレーム部
	document[xFrm].hidName.value = parent.fraMeisai.document.frmSyusei.hidName.value //摘要名称 リストフレーム部
	document[xFrm].hidMongonL.value = parent.fraMeisai.document.frmSyusei.hidMongonL.value //摘要文言 リストフレーム部
	document[xFrm].hidTekiyoKubun.value = parent.fraMeisai.document.frmSyusei.hidTekiyoKubun.value //適用区分 リストフレーム部
	document[xFrm].hidKigyoNM.value = parent.fraMeisai.document.frmSyusei.hidKigyoNM.value //企業略称 リストフレーム部
	document[xFrm].hidCodeFrom.value = parent.fraMeisai.document.frmSyusei.hidCodeFrom.value //摘要CD リストフレーム部
	document[xFrm].hidCodeTo.value = parent.fraMeisai.document.frmSyusei.hidCodeTo.value //摘要CD リストフレーム部
	document[xFrm].hidName.value = parent.fraMeisai.document.frmSyusei.hidName.value //摘要名称 リストフレーム部
	document[xFrm].hidMongonL.value = parent.fraMeisai.document.frmSyusei.hidMongonL.value //摘要文言 リストフレーム部

}

-->
</script>
</head>

<%
	Dim agstrKigyoMTbl()		'企業情報検索結果格納配列
	Dim aglngKigyoCnt			'企業情報検索結果件数
	Dim agintKigyoResult		'企業情報検索結果

	Dim aglngKigyoCd	   		'引継企業コード	
	Dim agintPhase				'フェーズ（登録／更新／複写）	
	Dim agstrKigyoCd			'企業CD 明細フレーム／リストフレーム部
	Dim agstrTekiyoCD  			'摘要CD 明細フレーム部
	Dim agstrTekiyoNM           '摘要名称 明細フレーム部
	Dim agstrMongon             '摘要文言 明細フレーム部
	Dim agintTekiyoKubun        '摘要区分 明細フレーム／リストフレーム部
	Dim agstrKigyoNM            '企業略称／リストフレーム部
	Dim agstrCodeFrom           '摘要CD／リストフレーム部
	Dim agstrCodeTo             '摘要CD／リストフレーム部
	Dim agstrName               '摘要名称／リストフレーム部
	Dim agstrMongonL            '摘要文言／リストフレーム部
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'フェーズ
	agintPhase = CInt(Request("hidPhase"))
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'選択摘要CD
	agstrTekiyoCD = Request("hidTekiyoCD")
	'選択摘要名称
	agstrTekiyoNM = Request("hidTekiyoNM")
	'選択摘要文言
	agstrMongon = Request("hidMongon")
	'選択企業CD
	agstrKigyoCd = Request("hidKigyoCD")
	'摘要区分
	agintTekiyoKubun = Request("hidTekiyoKubun")
	
	If agintPhase = 3 Then
	'複写
		call asCopyHTML	
	Else
	'登録/更新
		call asInsUpdHTML
	End If
	
%>
<script Language="JavaScript">
<!--	
	//ボタンDISABLED解除
	parent.fraCommand.afDisabledOff();
-->
</script>
<%
End sub
%>

<%
Sub asInsUpdHTML()
'************************************************************************
'*  関数名　　: Sub asInsUpdHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録/更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/25 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
%>
	<center>
	<form action="meisai.asp" method="post" name="frmUpdate" target="fraMeisai" onsubmit="return false">
<%'明細画面からの引継情報%>
	<INPUT type="hidden" name="hidUpdPhase" value="1">	                <%'明細行の状態フェイズ%>
	<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">		<%'更新フェイズ%>
	<INPUT type="hidden" name="hidUpFlg" value="1">
	<INPUT type="hidden" name="hidKigyoCD" value="<%=agstrKigyoCd%>">	<%'企業CD リストフレーム部%>
	<INPUT type="hidden" name="hidKigyoNM" value="">               	    <%'企業略称 リストフレーム部%>
	<INPUT type="hidden" name="hidCodeFrom" value="">	                <%'摘要CD リストフレーム部%>
	<INPUT type="hidden" name="hidCodeTo" value="">	                    <%'摘要CD リストフレーム部%>
	<INPUT type="hidden" name="hidName" value="">	                    <%'摘要名称 リストフレーム部%>
	<INPUT type="hidden" name="hidMongonL" value="">	                <%'摘要文言 リストフレーム部%>
	<INPUT type="hidden" name="hidTekiyoKubun" value="">                <%'摘要区分 リストフレーム部%>
	
	<table height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="50px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要CD</font></td>
			<td nowrap width="220px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要名称</font></td>
			<%If CStr(agintTekiyoKubun) = "3" Then%>
				<td nowrap width="430px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要文言</font></td>
			<%End If%>
		</tr>
		<tr>
			<%If agintPhase = 2 Then%>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
					<% = agstrTekiyoCD %>
				</td>
				<INPUT type="hidden" name="txtTekiyoCD" value="<% = agstrTekiyoCD %>">
			<%Else%>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<INPUT type="text" name="txtTekiyoCD" maxlength="4" style="height: 18px; width: 50px; text-align:right" 
					value="<% = agstrTekiyoCD %>">
				</td>
			<%End If%>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtTekiyoNM" maxlength="30" style="height: 18px; width: 220px; text-align:left" 
				value="<% = agstrTekiyoNM %>">
			</td>
			<%If CStr(agintTekiyoKubun) = "3" Then%>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<INPUT type="text" name="txtMongon" maxlength="60" style="height: 18px; width: 430px; text-align:left" 
					value="<% = agstrMongon %>">
				</td>
			<%Else%>
				<INPUT type="hidden" name="txtMongon" value="">
			<%End If%>
		</tr>
	</table>
	<table>
		<tr><td align="center">
			<table>
				<%If agintPhase = 2 Then%>
					<tr>
						<td align="center">
							<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 85px"
								onclick="javascript:if(afAddDateChk()){if(confirm('更新しますか？')==false){return false;}else{parent.fraCommand.afDisabledOn();frmUpdate.hidUpdPhase.value='2';frmUpdate.submit();}}"
									id="btnUpdate" name="btnUpdate">
						</td>
						<%If CStr(Session("ComType"))=CON_ASPIT Then%>
						<td>&nbsp;</td>
						<td align="center">
							<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 85px"
								onclick="javascript:if(confirm('削除しますか？')==false){return false;}else{parent.fraCommand.afDisabledOn();afSetDate('frmUpdate');frmUpdate.hidUpdPhase.value='3';frmUpdate.submit();}"
									id="btnDelete" name="btnDelete">
						</td>
						<%End If%>
					</tr>
				<%Else%>
					<tr>
						<td align="center">
							<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 85px"
								onclick="javascript:if(afAddDateChk()){if(confirm('登録しますか？')==false){return false;}else{parent.fraCommand.afDisabledOn();frmUpdate.hidUpdPhase.value='1';frmUpdate.submit();}}"
									id="btnInsert" name="btnInsert">
						</td>
					</tr>
				<%End If%>
			</table>
		</td></tr>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asCopyHTML()
'************************************************************************
'*  関数名　　: Sub asCopyHTML() 
'*  版数　　　: 001
'*  機能概要　: 複写時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/25 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim xSql
Dim strKoumoku              '項目名

	'◆◆◆ 該当する企業CD/企業名称を検索するクエリを作成 ◆◆◆
	If  Session("wk_ComType") = 2 Then
		'仕入先でログインした場合
		xSql = " SELECT M_摘要管理.企業CD, M_企業.企業略称, M_摘要管理.摘要区分 "
		xSql = xSql & " FROM M_摘要管理 "
		xSql = xSql & " INNER JOIN M_企業選択 "
		xSql = xSql & " ON M_企業選択.企業CD = M_摘要管理.企業CD "
		xSql = xSql & " AND M_企業選択.仕入先CD = M_摘要管理.仕入先CD "
		xSql = xSql & " LEFT JOIN M_企業 "
		xSql = xSql & " ON M_企業.企業CD = M_企業選択.企業CD"
		xSql = xSql & " WHERE M_企業選択.仕入先CD=" & aglngKigyoCd
		xSql = xSql & " AND M_企業選択.企業CD<>" & agstrKigyoCd
		xSql = xSql & " AND M_摘要管理.摘要区分=" & agintTekiyoKubun
		xSql = xSql & " ORDER BY M_摘要管理.企業CD ASC "
	Else
		'企業でログインした場合
		xSql = " SELECT M_摘要管理.仕入先CD, M_仕入先.仕入先略称, M_摘要管理.摘要区分 "
		xSql = xSql & " FROM M_摘要管理 "
		xSql = xSql & " INNER JOIN M_企業選択 "
		xSql = xSql & " ON M_企業選択.企業CD = M_摘要管理.企業CD "
		xSql = xSql & " AND M_企業選択.仕入先CD = M_摘要管理.仕入先CD "
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & " ON M_仕入先.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " WHERE M_企業選択.企業CD=" & aglngKigyoCd
		xSql = xSql & " AND M_企業選択.仕入先CD<>" & agstrKigyoCd
		xSql = xSql & " AND M_摘要管理.摘要区分=" & agintTekiyoKubun
		xSql = xSql & " ORDER BY M_摘要管理.仕入先CD ASC "	
	End If

	' クエリを実行して検索結果を配列に取得
	agintKigyoResult = cfMkArraySearchData(xSql, aglngKigyoCnt, agstrKigyoMTbl, true)
	
	select case agintKigyoResult
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asCopyHTML(update.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe50")
		Call asDisplayMsg(1001)
		exit sub
	case SQL_DATA_NONE	' 検索該当データ無し
		Call asDisplayMsg(100)
		exit sub
	end select
	
	'項目名を設定
	If  Session("wk_ComType") = 2 Then
	'仕入先にて
		strKoumoku="企業名"
	Else
	'企業にて
		strKoumoku="仕入先名"
	End If
	
%>
	<center>
	<form action="meisai.asp" method="post" name="frmCopy" target="fraMeisai" onsubmit="return false">
	<%'明細画面からの引継情報%>
		<INPUT type="hidden" name="hidUpdPhase" value="4">	                <%'明細行の状態フェイズ%>
		<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">	    <%'更新フェイズ%>
		<INPUT type="hidden" name="hidUpFlg" value="1">
		<INPUT type="hidden" name="hidKigyoCD" value="<%=agstrKigyoCd%>">	<%'企業CD リストフレーム部%>
		<INPUT type="hidden" name="hidKigyoNM" value="">               	    <%'企業略称 リストフレーム部%>
		<INPUT type="hidden" name="hidCodeFrom" value="">	                <%'摘要CD リストフレーム部%>
		<INPUT type="hidden" name="hidCodeTo" value="">	                    <%'摘要CD リストフレーム部%>
		<INPUT type="hidden" name="hidName" value="">	                    <%'摘要名称 リストフレーム部%>
		<INPUT type="hidden" name="hidMongonL" value="">	                <%'摘要文言 リストフレーム部%>
		<INPUT type="hidden" name="hidTekiyoKubun" value="">                <%'摘要区分 リストフレーム部%>
	<table><tr><td>	
	<font color="red"><strong>※選択された企業の現在登録されている摘要設定を上書きします。</strong></font>
	</td></tr></table>
	<table height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white"><%=strKoumoku%></font>
			</td>
			<td nowrap width="275px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selKigyo" id="selKigyo" style="width:275px">
					<% call csMakeList(agstrKigyoMTbl,0,1,0,false,aglngKigyoCnt) %>
				</select>
			</td>
		</tr>
	</table>
	<table>
		<tr><td align="center">
			<table>
				<tr>
					<td width="35%">&nbsp;</td>
					<td width="15%" align="center">
						<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 85px"
							onclick="javascript:if(confirm('複写登録を実行しますが、よろしいですか？')==false){return false;}else{parent.fraCommand.afDisabledOn();afSetDate('frmCopy');frmCopy.submit();}"
								id="btnUpdate" name="btnUpdate">
					</td>
					<td width="30%">&nbsp;</td>
				</tr>
			</table>
		</td></tr>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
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
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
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
		afGetMessage = "複写先企業がありません"
	Case 200
		afGetMessage = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありません"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています<BR>検索をやり直してください"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>
