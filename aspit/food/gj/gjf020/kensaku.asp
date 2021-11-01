<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 12.9.12 発注コメント機能追加対応 by tamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
'■変数宣言
Dim apintErrCd			'エラーコード
'科目一覧用変数
Dim apstrKamokuDataTbl()
Dim apintKamokuDataCnt
'仕入先一覧用変数
Dim apstrShiireDataTbl()
Dim apintShiireDataCnt

Dim apstrLblNouhinbiDate	'納品日ラベル
Dim apintHattyuCommentUseFlg	'発注コメント使用可否 (0:使用しない 1or2:使用する) 仕入先ログイン時のみ使用

	'主処理
	Call asMain()
	
Sub asMain
'************************************************************************
'*	関数名		: asMain
'*	機能概要	: メイン処理
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'*				: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):DB接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		apintErrCd = 99
		Call asErrorHTML
		Exit Sub
	End If
	
	'データ取得
	Select Case SESSION("PROCID")
	'仕入先ログイン時
	Case P_CON_PROGRAM_ID_SHIIRE
		'検索条件の科目データ取得
		If Not afGetKamoku() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If
	
	'企業ログイン時
	Case P_CON_PROGRAM_ID_KIGYOU
		'検索条件の仕入先データ取得
		If Not afGetShiireData() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If
	End Select
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'データベース接続解除
	Call cfCloseDatabase
	
	'HTML作成
	Call asMakeHTML
	
End Sub

'************************************************************************
'*	関数名		: afGetKamoku
'*	機能概要	: 検索条件の科目データ取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		:
'*	更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Function afGetKamoku()
	Dim xSql
	Dim xResult
	
On Error Resume Next

	afGetKamoku = False
	
	xSql = ""
	xSql = xSql & "SELECT M_科目.科目CD"
	xSql = xSql & "     , M_科目.科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE M_科目.企業CD = " & Request("hidSelectKigyoCd")
	xSql = xSql & "   AND M_科目.集計科目CD = 0"
	xSql = xSql & " ORDER BY M_科目.企業CD,M_科目.科目CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintKamokuDataCnt,apstrKamokuDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetKamoku","kensaku.asp",xSql)
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
	End Select

	afGetKamoku = True
	
End Function

'************************************************************************
'*  関数名		: afGetShiireData
'*  機能概要	: 検索条件の仕入先データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Function afGetShiireData()
	Dim xSql
	Dim xResult
	
On Error Resume Next

	afGetShiireData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     M_食材在庫情報_卸.業者CD"
	xSql = xSql & "     , M_仕入先.仕入先略称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_食材在庫情報_卸 "
	xSql = xSql & "     INNER JOIN M_仕入先 "
	xSql = xSql & "         ON M_食材在庫情報_卸.業者CD = M_仕入先.仕入先CD "
	xSql = xSql & " WHERE"
	xSql = xSql & "     M_食材在庫情報_卸.企業CD = " & Session("wk_ComCD")
	xSql = xSql & "     AND M_食材在庫情報_卸.在庫管理区分1 <> 0 "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     M_食材在庫情報_卸.業者CD"
	xSql = xSql & "     , M_仕入先.仕入先略称 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     M_食材在庫情報_卸.業者CD"
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintShiireDataCnt,apstrShiireDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetShiireData","kensaku.asp",xSql)
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
	End Select
	
	afGetShiireData = True
	
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
On Error Resume Next

	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	If Right(Trim(SESSION("PROCID")),1) = "9" Then
		xSql = xSql & " WHERE 企業区分=3"
	Else
		xSql = xSql & " WHERE 企業区分=2"
	End If
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

'************************************************************************
'*  関数名      : asMakeHTML
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev 12.9.12 発注コメント機能追加対応 by tamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
Sub asMakeHTML()
Dim xIdx
Dim xHattyuCommentDisp
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<style type="text/css">
<!--
.clearfix:after {
	visibility: hidden;
	display: block;
	font-size: 0;
	content: " ";
	clear: both;
	height: 0;
}
-->
</style>
</head>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script language="javascript">
<!--
	history.forward(); 

//曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.hidNen","document.frmSearch.hidTuki","document.frmSearch.hidHi","HattyuYoubi" %>
	return true;
}

var subWin;
//企業・店舗検索ｻﾌﾞｳｨﾝﾄﾞｳ CLOSE処理
function asSubWinClose(){

	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//仕入先検索ｳｨﾝﾄﾞｳを開く
function asOpenShiireWin(vKigyoCd,vShiireForm){

	var url
	var option
	url = '../subwin/shiire_zaiko/shiire_zaiko.asp?selShiire=' + vShiireForm + '&apstrKigyo=' + vKigyoCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//発注コメント表示チェックボックス押下時処理
function asChkHattyuComment(){
	//発注コメント
	if(document.frmSearch.chkHattyuCommentDisp.checked == true){
		document.frmSearch.hidHattyuCommentChkFlg.value = 1
		parent.fraMeisai.document.frmMeisai.hidHattyuCommentChkFlg.value=1;
	}else{
		document.frmSearch.hidHattyuCommentChkFlg.value = 0
		parent.fraMeisai.document.frmMeisai.hidHattyuCommentChkFlg.value=0;
	}
}
-->
</script>
<%

Select Case SESSION("PROCID")
'仕入先ログイン時
Case P_CON_PROGRAM_ID_SHIIRE

	'発注コメント使用フラグ
	if request("hidHattyuCommentKubun") <> "" then
		apintHattyuCommentUseFlg = cint(request("hidHattyuCommentKubun"))
	else
		apintHattyuCommentUseFlg = 0
	end if
	if apintHattyuCommentUseFlg > 0 then
		xHattyuCommentDisp = "block"
	else
		xHattyuCommentDisp = "none"
	end if
%>
<body>
<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai">
	<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
		<td>
			<table width="335px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
			<tr bgcolor=<% = REFER_TABLE_TITLE %>>
				<td nowrap width="85px" align="left">
					<font color="white">企業名</font>
				</td>
				<td nowrap width="250px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<%=request("hidKigyouNm")%>
				</td>
			</tr>
			<tr bgcolor=<% = REFER_TABLE_TITLE %>>
				<td nowrap width="85px" align="left">
					<%If CStr(Request("hidrdoJyoken")) = "0" Then%>
					<font color="white">発注日</font>
					<%Else%>
					<font color="white"><% = apstrLblNouhinbiDate %></font>
					<%End If%>
				</td>
				<td nowrap width="250px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<%= Request("hidHattyubi")%>
				</td>
			</tr>
			<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   				<td nowrap width="85px" align="left">
   					<font color="white">最終発注時間</font>
   				</td>
				<td nowrap width="250px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<%= cfsetspace(Request("hidShimeTime"))%>
				</td>
			</tr>
			<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   				<td nowrap width="85px" align="left">
   					<font color="white">改ページ</font>
   				</td>
   			<%if apintHattyuCommentUseFlg > 0 then%>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr>
							<td nowrap width="*" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
								<label for="radChgPage_0">
									<input type="radio" name="radChgPage" id="radChgPage_0" value="0" checked onclick="parent.fraMeisai.document.frmMeisai.hidChgPage.value=this.value;">なし
								</label>
								<label for="radChgPage_1">
									<input type="radio" name="radChgPage" id="radChgPage_1" value="1" onclick="parent.fraMeisai.document.frmMeisai.hidChgPage.value=this.value;">店舗単位
								</label>
							</td>
							<td nowrap width="30px" bgcolor="<% = REFER_TABLE_FIELD %>">
								<div id="divHattyuCommentCheckbox" style="display:<%=xHattyuCommentDisp%>;">
									&nbsp;<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox" onclick="asChkHattyuComment();">
								</div>
							</td>
							<td nowrap width="100px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">						
								<label for="HattyuCommentCheckbox" style="display:<%=xHattyuCommentDisp%>;">
									発注コメント表示
								</label>
							</td>
						</tr>
					</table>
				</td>
   			<%else%>
				<td nowrap width="250px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="radChgPage_0">
						<input type="radio" name="radChgPage" id="radChgPage_0" value="0" checked onclick="parent.fraMeisai.document.frmMeisai.hidChgPage.value=this.value;">なし
					</label>
					<label for="radChgPage_1">
						<input type="radio" name="radChgPage" id="radChgPage_1" value="1" onclick="parent.fraMeisai.document.frmMeisai.hidChgPage.value=this.value;">店舗単位
					</label>
				</td>   			
   			<%end if%>
			<input type="hidden" name="hidHattyuCommentChkFlg">
			<input type="hidden" name="hidHattyuCommentKubun" value="<%= apintHattyuCommentUseFlg%>">
			</tr>
            <!--科目選択-->
			<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   				<td nowrap width="85px" align="left">
					<font color="white">科目名</font>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selKamoku" id="selKamoku" style="width:100%">
						<%Call csMakeList(apstrKamokuDataTbl, 0, 1, Null, True, apintKamokuDataCnt)%>
					</select>
				</td>
			</tr>
    <!--出力条件-->
	<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   		<td nowrap align="left">
			<font color="white">出力条件</font>
		</td>
		<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
			<label for="idchkKamokuTanni">
				<input type="checkbox" name="chkKamokuTanni" id="idchkKamokuTanni">科目単位での出力有
			</label>
		</td>
	</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidSelectKigyoCd" value=<%= Request("hidSelectKigyoCd")%> >
	<input type="hidden" name="hidKigyouNm"      value="<%= Request("hidKigyouNm")%>">
	<input type="hidden" name="hidHattyubi"      value=<%= Request("hidHattyubi")%>>
	<input type="hidden" name="hidrdoJyoken"     value=<%= Request("hidrdoJyoken")%>>
	<input type="hidden" name="hidSaikensaku"    value="0">
</form>
</body>
<%
'企業ログイン時
Case P_CON_PROGRAM_ID_KIGYOU
%>
<body onload="afGetYoubi();" onunload="asSubWinClose();">
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>
<center>
<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai">
	<table width="420px" border="1" style="margin-top:15px;" cellspacing="1" bordercolor="#808080" bordercolordark="#C0C0C0" bordercolorlight="#8DBC8F">
	<tr>
		<td nowrap width="60px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
			<font color="white">日付指定</font>
		</td>
		<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>" class="clearfix">
			<label for="rdoShitei_0" style="float:left;">
				<input type="radio" value="0" name="rdoShitei" id="rdoShitei_0" onclick="Day.innerHTML='受注日'" checked>受注日指定
			</label>
			<label for="rdoShitei_1" style="float:left;">
				<input type="radio" value="1" name="rdoShitei" id="rdoShitei_1" onclick="Day.innerHTML='<% = apstrLblNouhinbiDate %>'"><% = apstrLblNouhinbiDate %>指定
			</label>
			<input TYPE="button" VALUE="入力リセット" style="float:right;" onclick="reset();afGetCookie();afGetYoubi();Day.innerHTML='受注日'" id=button1 name=button1>
		</td>
	</tr>
	<tr>
		<!--発注日-->
		<td nowrap width="60px" align="left" bgcolor="#669966">
			<font color="white"><label id="Day">受注日</label></font>
		</td>
		<td nowrap width="240px" bgcolor=<% = REFER_TABLE_FIELD %>>
			<select size="1" id="selYear" name="hidNen" style="height:22px; width:55px;" onchange="afGetYoubi();">
				<%For xIdx = CLng(DatePart("yyyy", DateAdd("yyyy", -1, Now))) To  CLng(DatePart("yyyy", DateAdd("yyyy", 1, Now)))%>
				<option value="<%= xIdx%>" <%If xIdx = CLng(DatePart("yyyy", Now)) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>年
			<select size="1" id="selMonth" name="hidTuki" style="height:22px; width:40px;" onchange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
				<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = CInt(DatePart("m", Now)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" id="selDay" name="hidHi" style="height:22px; width:40px" onchange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
				<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = CInt(DatePart("d", Now)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日
			<font id="HattyuYoubi"></font>　
			<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
			 onclick="csSetCalender('selYear','selMonth','selDay',Day.innerHTML,null,afGetYoubi,'<%=CLng(DatePart("yyyy", DateAdd("yyyy", -1, Now)))%>','<%=CLng(DatePart("yyyy", DateAdd("yyyy", 1, Now)))%>');">
	    </td>
	</tr>
    <!--改ページ-->
	<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   		<td nowrap width="85px" align="left">
   			<font color="white">改ページ</font>
   		</td>
		<td nowrap width="250px" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
			<label for="radChgPage_0">
				<input type="radio" name="radChgPage" id="radChgPage_0" value="0" checked>なし
			</label>
			<label for="radChgPage_1">
				<input type="radio" name="radChgPage" id="radChgPage_1" value="1">店舗単位
			</label>
		</td>
	</tr>
    <!--仕入先選択-->
	<tr bgcolor=<% = REFER_TABLE_TITLE %>>
		<td nowrap bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;"
		 onclick="asSubWinClose();asOpenShiireWin(<%=Session("wk_ComCD")%>,'frmSearch.selShiire');">
			<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
			<tr>
				<td align="left">
					<font color="white">仕入先名</font>
				</td>
				<td align="right">
					<img src="../images/megane.gif" width="17px" height="17px">
				</td>
				<td width="10px"></td>
			</tr>
			</table>
			<input type="hidden" name="hidSelShiireCd">
		</td>
		<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
			<select name="selShiire" style="width:100%">
				<%Call csMakeList(apstrShiireDataTbl, 0, 1, Null, True, apintShiireDataCnt)%>
			</select>
		</td>
	</tr>
    <!--出力条件-->
	<tr bgcolor=<% = REFER_TABLE_TITLE %>>
   		<td nowrap align="left">
			<font color="white">出力条件</font>
		</td>
		<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
			<label for="idchkKamokuTanni">
				<input type="checkbox" name="chkKamokuTanni" id="idchkKamokuTanni">科目単位での出力有
			</label>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase"   value="1">
	<input type="hidden" name="hidSession" value="<%=session.SessionID%>">
</form>
</center>
</body>
<%
End Select
%>
</html>
<%
	Call csSetCookie
	Call csGetCookie
%>
<script Language="JavaScript">
<!--
function afGetCookie(){
	//出力条件
	if (csGetCookie("idchkKamokuTanni")=='true'){
		$("#idchkKamokuTanni").attr("checked",true);
	}else{
		$("#idchkKamokuTanni").attr("checked",false);
	}
	
	switch ('<%=SESSION("PROCID")%>') {
	case '<%=P_CON_PROGRAM_ID_SHIIRE%>':
	//仕入先ログイン時

		//発注コメント表示
		<%if apintHattyuCommentUseFlg > 0 then	%>
			if (csGetCookie("HattyuCommentCheckbox")=='true'){
				$("#HattyuCommentCheckbox").attr("checked",true);
				document.frmSearch.hidHattyuCommentChkFlg.value = 1;
			}else{
				$("#HattyuCommentCheckbox").attr("checked",false);
				document.frmSearch.hidHattyuCommentChkFlg.value = 0;
			}
		<%else%>
			document.frmSearch.hidHattyuCommentChkFlg.value = 0;
		<%end if%>
	//科目
	var jKamoku
		jKamoku = csGetCookie("chkKamokuTanni"+'<%=Request("hidSelectKigyoCd")%>');
		$("#selKamoku").val(jKamoku);
		parent.fraKensaku.document.frmSearch.hidSaikensaku.value = "1";
		parent.fraKensaku.document.frmSearch.submit();
		break;
	}
	
}
//=================================================
// 画面ロード時
//=================================================
$(function() {
	//クッキー取得
	afGetCookie();
})

-->
</script>


<%
End Sub

'************************************************************************
'*  関数名		: asErrorHTML
'*  機能概要	: エラーHTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Sub asErrorHTML()
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>