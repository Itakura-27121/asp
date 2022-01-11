<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 一覧検索画面を表示
'*  備考        : 
'*  更新履歴    : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim agstrFileKbn()	    'ファイル区分配列
Dim agintFileKbnCnt	    'ファイル区分数
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<%
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		call asErrorHTML(99)
		exit sub
	end if
	
	'ファイル区分マスタ情報取得
	if not afGetFileKbnData() then exit sub

	'検索画面表示
	call asHTML()

End Sub
%>
<%
Function afGetFileKbnData()
'************************************************************************
'*  関数名　　: Function afGetFileKbnData() 
'*  版数　　　: 001
'*  機能概要　: ファイル区分マスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetFileKbnData = false
	
	xSql = " SELECT ﾌｧｲﾙ区分,ﾌｧｲﾙ区分名称 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分 "
	xSql = xSql & " ORDER BY ﾌｧｲﾙ区分"
	select case cfMkArraySearchData(xSql,agintFileKbnCnt,agstrFileKbn,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetFileKbnData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintFileKbnCnt = 0
	end select

	afGetFileKbnData = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名      : asHTML() 
'*  機能概要    : 検索画面表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim aplngCnt
Dim xIdx
Dim xSelected
Dim xData
Dim xData2
Dim xChecked
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//引継ぎ条件のセット
function afSetJouken()
{
	if(frmKensaku.hidSentaku.value == 1){
	//明細のhiddenを検索のhiddenへ
		frmKensaku.hidHoziJouken.value=parent.fraList.frmList.hidHoziJouken.value;
	}else{
		frmKensaku.hidHoziJouken.value="";
	}
}
//検索時入力チェック
function afChkKensaku()
{  
	if(frmKensaku.hidKoumoku.value==0 && frmKensaku.hidGaiyou.value==0
		&& frmKensaku.txtKeyword.value!=''){
		alert("キーワード入力時は、キーワード検索対象を選択してください");
		frmKensaku.chkKoumoku.focus();
		return false;
	}
	//キーワードSQLチェック
	<% csChkSQL "document.frmKensaku.txtKeyword" %>
	
	//掲載日(From,To)妥当チェック
	if ((frmKensaku.selKeisaiYFrom.value != "")||(frmKensaku.selKeisaiMFrom.value != "")
		||(frmKensaku.selKeisaiDFrom.value != "")){
		<% csChkDate "frmKensaku.selKeisaiYFrom", "frmKensaku.selKeisaiMFrom", "frmKensaku.selKeisaiDFrom" %>
	}
	if ((frmKensaku.selKeisaiYTo.value != "")||(frmKensaku.selKeisaiMTo.value != "")
		||(frmKensaku.selKeisaiDTo.value != "")){
		<% csChkDate "frmKensaku.selKeisaiYTo", "frmKensaku.selKeisaiMTo", "frmKensaku.selKeisaiDTo" %>
	}
	
	//対象年月日(From,To)大小比較チェック
	if ((frmKensaku.selKeisaiYFrom.value != "")&&(frmKensaku.selKeisaiMFrom.value != "")
		&&(frmKensaku.selKeisaiDFrom.value != "")&&(frmKensaku.selKeisaiYTo.value != "")
		&&(frmKensaku.selKeisaiMTo.value != "")&&(frmKensaku.selKeisaiDTo.value != "")){
		<% csDatecompare "frmKensaku.selKeisaiYFrom", "frmKensaku.selKeisaiMFrom", "frmKensaku.selKeisaiDFrom", _
						 "frmKensaku.selKeisaiYTo","frmKensaku.selKeisaiMTo","frmKensaku.selKeisaiDTo" %>
	}
	
	return true;
}
//投稿リンク遷移前 or 検索遷移前 hidden設定
function afSetKensakuJouken()
{
	frmKensaku.hidHoziFileKbn.value = frmKensaku.selFileKbn.value;
	frmKensaku.hidHoziKeyword.value = frmKensaku.txtKeyword.value;
	frmKensaku.hidHoziKeywordKoumoku.value = frmKensaku.hidKoumoku.value;
	frmKensaku.hidHoziKeywordGaiyou.value = frmKensaku.hidGaiyou.value;
	frmKensaku.hidHoziAndOr.value = frmKensaku.hidAndOr.value;
	frmKensaku.hidHoziDateFromY.value = frmKensaku.selKeisaiYFrom.value;
	frmKensaku.hidHoziDateFromM.value = frmKensaku.selKeisaiMFrom.value;
	frmKensaku.hidHoziDateFromD.value = frmKensaku.selKeisaiDFrom.value;
	frmKensaku.hidHoziDateToY.value = frmKensaku.selKeisaiYTo.value;
	frmKensaku.hidHoziDateToM.value = frmKensaku.selKeisaiMTo.value;
	frmKensaku.hidHoziDateToD.value = frmKensaku.selKeisaiDTo.value;
	frmKensaku.hidHoziNew.value = frmKensaku.hidJouken.value;
	frmKensaku.hidHoziTaishou.value = frmKensaku.selTaishou.value;
	frmKensaku.hidHoziSentaku.value = frmKensaku.hidSentaku.value;
}
//-->
</script>

<body onload="afSetKensakuJouken();frmKensaku.submit();" style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="780">
	<tr>
	    <td><img Src="../image/header/pdl-ichiran.gif" WIDTH="776" HEIGHT="55"></td>
	</tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
		<table width="750" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td width="10px">&nbsp;</td>
				<td width="390px" align="left">
					<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmDefault" target="_parent">
					<img src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27" name="btnTop" alt="TOPへ戻る"
					onclick="frmDefault.submit();" style="cursor:pointer;">
					</form>
				</td>
			</tr>
		</table>
	</td></tr>
	<tr><td>
		<table>
			<tr>		
				<td width="15%">&nbsp;</td>
				<td width="85%">
					<form action="list.asp" method="post" id="frmKensaku" name="frmKensaku" target="fraList">
					<table border="0" cellpadding="0" cellspacing="0">
						<!--ファイル区分-->
						<%
						xData = 0
						if CStr(Request("hidHoziFileKbn")) <> "" then
							xData = Request("hidHoziFileKbn")
						end if
						%>
						<tr><td>
							<table>								
								<tr>				
									<td width="80px">ファイル区分</td>
									<td>
										<select size="1" id="selFileKbn" name="selFileKbn" style="WIDTH:200px">
										 <option value="0"></option>
<%
										call csMakeList(agstrFileKbn,0,1,xData,false,agintFileKbnCnt)
%>
										</select>
									</td>
								</tr>				
								
								
							</table>
						</td></tr>
						<!--キーワード-->
						<%
						xData = ""
						if CStr(Request("hidHoziKeyword")) <> "" then
							xData = Request("hidHoziKeyword")
						end if
						redim xChecked(1)
						select case CStr(Request("hidHoziAndOr"))
						case "0"
							xChecked(0) = "checked"
							xData2 = 0
						case "1"
							xChecked(1) = "checked"
							xData2 = 1
						case else
							xChecked(1) = "checked"
							xData2 = 1
						end select
						%>
						<tr><td>
							<table>
								<tr>
									<td width="80px">キーワード</td>
									<td><input type="text" name="txtKeyword" value="<%=xData%>" style="width: 416px" maxlength="40">&nbsp;&nbsp;</td>
									<td>
										<input type="radio" name="rdoAndOr" value="0" <%=xChecked(0)%> onclick="frmKensaku.hidAndOr.value=this.value;">&nbsp;AND
										<input type="radio" name="rdoAndOr" value="1" <%=xChecked(1)%> onclick="frmKensaku.hidAndOr.value=this.value;">&nbsp;OR
										<input type="hidden" name="hidAndOr" value="<%=xData2%>">
									</td>
								</tr>
							</table>
						</td></tr>
						<%
						redim xData(1)
						redim xChecked(1)
						if CStr(Request("hidHoziKeywordKoumoku")) = "1" then
							xChecked(0) = "checked"
							xData(0) = 1
						else
							xChecked(0) = ""
							xData(0) = 0				
						end if
						if CStr(Request("hidHoziKeywordGaiyou")) = "1" then
							xChecked(1) = "checked"
							xData(1) = 1
						else
							xChecked(1) = ""
							xData(1) = 0				
						end if
						%>
						<tr><td>
							<table>
								<tr>
									<td width="80px">&nbsp;</td>
									<td>
										<input type="checkbox" name="chkKoumoku" value="<%=xData(0)%>" <%=xChecked(0)%> onclick="if(this.checked==true){frmKensaku.hidKoumoku.value=1}else{frmKensaku.hidKoumoku.value=0}">&nbsp;項目名&nbsp;&nbsp;
										<input type="hidden" name="hidKoumoku" value="<%=xData(0)%>">
										<input type="checkbox" name="chkGaiyou" value="<%=xData(1)%>" <%=xChecked(1)%> onclick="if(this.checked==true){frmKensaku.hidGaiyou.value=1}else{frmKensaku.hidGaiyou.value=0}">&nbsp;概要&nbsp;&nbsp;
										<input type="hidden" name="hidGaiyou" value="<%=xData(1)%>">
									</td>
								</tr>
							</table>
						</td></tr>
						<tr><td>&nbsp;</td></tr>
						<!--掲載日-->
						<tr><td>
							<table><tr>
								<td width="80px">掲載日</td>
								<td>
									<select name="selKeisaiYFrom">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateFromY")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = left(cfSetDatetime(),4)
									else
										xData = Request("hidHoziDateFromY")
									end if
									%>
									<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
									<% if CStr(xIdx) = CStr(xData) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									年&nbsp;
								</td>
								<td>
									<select name="selKeisaiMFrom">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateFromM")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = mid(cfSetDatetime(),6,2)
									else
										xData = Request("hidHoziDateFromM")
									end if
									%>
									<% for xIdx = 1 to 12 %>
									<% if CStr(right("00" & xIdx,2)) = CStr(right("00" & xData,2)) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									月&nbsp;
								</td>
								<td>
									<select name="selKeisaiDFrom">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateFromD")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = mid(cfSetDatetime(),9,2)
									else
										xData = Request("hidHoziDateFromD")
									end if
									%>
									<% for xIdx = 1 to 31 %>
									<% if CStr(right("00" & xIdx,2)) = CStr(right("00" & xData,2)) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									日&nbsp;
								</td>

								<td>&nbsp;&nbsp;～&nbsp;&nbsp;</td>
								<td>
									<select name="selKeisaiYTo">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateToY")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = left(cfSetDatetime(),4)
									else
										xData = Request("hidHoziDateToY")
									end if
									%>
									<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
									<% if CStr(xIdx) = CStr(xData) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									年&nbsp;
								</td>
								<td>
									<select name="selKeisaiMTo">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateToM")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = mid(cfSetDatetime(),6,2)
									else
										xData = Request("hidHoziDateToM")
									end if
									%>
									<% for xIdx = 1 to 12 %>
									<% if CStr(right("00" & xIdx,2)) = CStr(right("00" & xData,2)) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									月&nbsp;
								</td>
								<td>
									<select name="selKeisaiDTo">
									<option value="">
									<%
									xData = ""
									if CStr(Request("hidHoziDateToD")) = "" and CStr(Request("hidMeisaiFlg")) <> "1" then
										xData = mid(cfSetDatetime(),9,2)
									else
										xData = Request("hidHoziDateToD")
									end if
									%>
									<% for xIdx = 1 to 31 %>
									<% if CStr(right("00" & xIdx,2)) = CStr(right("00" & xData,2)) then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<% else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
									<% end if%>
									<% next %>
									</select>
									日&nbsp;
								</td>
							  </tr>
						  </table>
						  </td>
						</tr>
						<%
						redim xChecked(2)
						select case CStr(Request("hidHoziNew"))
						case "0"
							xChecked(0) = "checked"
							xChecked(1) = ""
							xData = 0
						case "1"
							xChecked(0) = ""
							xChecked(1) = "checked"
							xData = 1
						case else
							xChecked(0) = "checked"
							xChecked(1) = ""
							xData = 0
						end select
						%>
						<tr><td>
							<table>
								<tr>
									<td width="80px"></td>
									<td>
										<input type="radio" name="rdoJouken" value="1" <%=xChecked(1)%> onclick="frmKensaku.hidJouken.value=this.value;">&nbsp;新着のみ&nbsp;
										<input type="radio" name="rdoJouken" value="0" <%=xChecked(0)%> onclick="frmKensaku.hidJouken.value=this.value;">&nbsp;全て&nbsp;
										<input type="hidden" name="hidJouken" value="<%=xData%>">
									</td>
								</tr>
							</table>
						</td></tr>
						<tr><td></td></tr>
						<!--掲載対象-->
						<%
						redim xSelected(5)
						select case CStr(Request("hidHoziTaishou"))
						case "1"
							xSelected(1) = "selected"
						case "2"
							xSelected(2) = "selected"
						case "3"
							xSelected(3) = "selected"
						case "4"
							xSelected(4) = "selected"
						case "5"
							xSelected(5) = "selected"
						case else
							xSelected(0) = "selected"
						end select
						%>
						<% if Session("ComType") = 1 then '管理者のみ表示 %>
						<tr><td>
							<table>								
								<tr>				
									<td width="80px">掲載対象</td>
									<td>
										<select size="1" id="selTaishou" name="selTaishou" style="WIDTH:200px">
											<option value="0" <%=xSelected(0)%>></option>
											<option value="1" <%=xSelected(1)%>>全利用者</option>
											<option value="2" <%=xSelected(2)%>>利用区分選択投稿</option>
											<option value="3" <%=xSelected(3)%>>企業選択投稿</option>
											<option value="4" <%=xSelected(4)%>>メニュー選択投稿</option>
											<option value="5" <%=xSelected(5)%>>ユーザ選択投稿</option>
										</select>
									</td>
								</tr>				
							</table>
						</td></tr>
						<% else %>
							<input type="hidden" name="selTaishou" value="0">
						<% end if %>
						<%
						xData = ""
						if CStr(Request("hidHoziSentaku")) <> "" then
							xData = Request("hidHoziSentaku")
						end if
						xChecked = ""
						if CStr(Request("hidHoziSentaku")) = "1" then
							xChecked = "checked"
						end if
						%>
						<tr>
						  <td>
						    <table>
						      <tr>
								<td width="80px">&nbsp;</td>
								<td width="280px"><input type="checkbox" name="chkSentaku" value="<%=xData%>" <%=xChecked%> onclick="if(this.checked==true){frmKensaku.hidSentaku.value=1}else{frmKensaku.hidSentaku.value=0}">&nbsp;検索結果から、さらに絞り込み検索&nbsp;&nbsp;</td>
								<input type="hidden" name="hidSentaku" value="<%=xData%>">
								<td>
									<img src="../Image/button/kensaku.gif" name="btnKensaku" value="検索" style="cursor:pointer;" alt="検索"
									onclick="if(afChkKensaku()){afSetKensakuJouken();afSetJouken();frmKensaku.submit();}" WIDTH="85" HEIGHT="27">
								</td>			
								<% if Session("ComType") = 1 then '管理者のみ表示 %>
								<td width="200px" align="right">
									<img src="../Image/button/sinki-touroku.gif" name="btnToukou" value="登録する" style="cursor:pointer;" alt="新規登録"
									onclick="frmKensaku.hidPhase.value=0;frmKensaku.target='_parent';frmKensaku.action='upload.asp';frmKensaku.submit();" WIDTH="85" HEIGHT="27">
								</td>
								<% end if %>				
							 </tr>
						   </table>
						 </td>
					   </tr>
					</table>
					<input type="hidden" name="hidPhase" value="0">				
					<input type="hidden" name="hidHoziJouken" value="<%=Request("hidHoziJouken")%>">
					<!--遷移からの戻り時、検索条件項目にセットする値↓-->
					<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
					<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
					<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
					<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
					<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
					<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
					<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
					<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
					<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
					<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
					<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
					<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
					<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
					<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
					<!--遷移からの戻り時、検索条件項目にセットする値↑-->
					</form>
				</td>
			</tr>
		</table>
		</td>
	</tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>


