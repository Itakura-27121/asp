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
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 一覧検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
Dim agstrCategory()	    'お知らせカテゴリ配列
Dim agintCategoryCnt	'お知らせカテゴリ数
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
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):データベース接続エラー " &  err.Description, "Error","inf")
		call asErrorHTML(99)
		exit sub
	end if
	
	'お知らせカテゴリマスタ情報取得
	if not afGetCategoryData() then exit sub

	'検索画面表示
	call asHTML()

End Sub
%>
<%
Function afGetCategoryData()
'************************************************************************
'*  関数名　　: Function afGetCategoryData() 
'*  版数　　　: 001
'*  機能概要　: お知らせカテゴリマスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
	
	afGetCategoryData = false
	
	xSql = " SELECT ｶﾃｺﾞﾘCD,ｶﾃｺﾞﾘ名称 "
	xSql = xSql & " FROM M_お知らせｶﾃｺﾞﾘ "
	xSql = xSql & " ORDER BY ｶﾃｺﾞﾘCD"
	select case cfMkArraySearchData(xSql,agintCategoryCnt,agstrCategory,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetCategoryData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintCategoryCnt = 0
	end select

	afGetCategoryData = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim aplngCnt
Dim xIdx
Dim xSelected
Dim xData
Dim xData2
Dim xChecked

call csGetCookie
call csSetCookie
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//引継ぎ条件のセット
function afSetJouken()
{
	if(frmKensaku.hidKensakuFlg.value == 1){
		if(frmKensaku.hidSentaku.value == 1){
		//明細のhiddenを検索のhiddenへ
			frmKensaku.hidHoziJouken.value=parent.fraList.frmList.hidHoziJouken.value;
		}else{
			frmKensaku.hidHoziJouken.value="";
		}
	}else{
		frmKensaku.hidHoziJouken.value="";
	}
	
}
//検索時入力チェック
function afChkKensaku()
{  
	if(frmKensaku.hidTitle.value==0 && frmKensaku.hidNaiyou.value==0
		&& frmKensaku.txtKeyword.value!=''){
		alert("キーワード入力時は、キーワード検索対象を選択してください");
		frmKensaku.chkTitle.focus();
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
	frmKensaku.hidKensakuHoukou.value = 0;
	frmKensaku.hidRcdNumber.value = 0;
	frmKensaku.hidHoziKensu.value = frmKensaku.selHyoujiKensuList.value;
	frmKensaku.hidHoziCategory.value = frmKensaku.selCategory.value;
	frmKensaku.hidHoziToukouTaishou.value = frmKensaku.selToukoutaishou.value;
	frmKensaku.hidHoziKeyword.value = frmKensaku.txtKeyword.value;
	frmKensaku.hidHoziAndOr.value = frmKensaku.hidAndOr.value;
	frmKensaku.hidHoziKeywordTitle.value = frmKensaku.hidTitle.value;
	frmKensaku.hidHoziKeywordNaiyou.value = frmKensaku.hidNaiyou.value;
	frmKensaku.hidHoziDateFromY.value = frmKensaku.selKeisaiYFrom.value;
	frmKensaku.hidHoziDateFromM.value = frmKensaku.selKeisaiMFrom.value;
	frmKensaku.hidHoziDateFromD.value = frmKensaku.selKeisaiDFrom.value;
	frmKensaku.hidHoziDateToY.value = frmKensaku.selKeisaiYTo.value;
	frmKensaku.hidHoziDateToM.value = frmKensaku.selKeisaiMTo.value;
	frmKensaku.hidHoziDateToD.value = frmKensaku.selKeisaiDTo.value;
	frmKensaku.hidHoziTemp.value = frmKensaku.hidTemp.value;
	frmKensaku.hidHoziJuyo.value = frmKensaku.hidJuyo.value;
	frmKensaku.hidHoziSentaku.value = frmKensaku.hidSentaku.value;
}
//ｸｯｷｰの設定
function afSetCookie(){
	var xKensu;
	xKensu = csGetCookie('hidKensu');
	if(xKensu !=''){
		frmKensaku.selHyoujiKensuList.value = csGetCookie('hidKensu');
	}
}

//add sta Rev 11.1.26
//検索ﾁｪｯｸ関数まとめ
function csjChkTogether(){

	if(afChkKensaku()){
		afSetKensakuJouken();
		frmKensaku.hidListPhase.value=0;
		afSetJouken();
		csSetCookie('hidKensu',frmKensaku.selHyoujiKensuList.value);
//		frmKensaku.submit();
		return true;
	}else{
		return false;
	}
}
//add end Rev 11.1.26
//-->
</script>

<body onload="afSetKensakuJouken();afSetCookie();frmKensaku.submit();" style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<img Src="../image/header/aspit-osi-list.gif" WIDTH="750px">
<!--	<img Src="../image/header/aspit-osi-list.gif" WIDTH="776" HEIGHT="55">-->
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
		<table width="750" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td width="10px">&nbsp;</td>
				<td width="390px" align="left">
					<form action="../portal/default.asp" method="post" name="frmDefault" target="_parent">
					<img src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27" name=btnTop alt="TOPへ戻る"
					onclick="frmDefault.submit();" style="cursor:pointer;">
					</form>
				</td>
				<% if Session("ComType") = 1 then '管理者のみ表示 %>
				<td width="340px" align="right">
					<img src="../Image/button/toukou.gif" name="btnToukou" value="投稿する" WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="投稿する"
					onclick="frmKensaku.hidPhase.value=0;frmKensaku.target='_parent';frmKensaku.action='toukou.asp';frmKensaku.submit();">
				</td>
				<td width="10px">&nbsp;</td>
				<% end if %>
			</tr>
		</table>
	</td></tr>
	<tr><td>
		<table>
			<tr>		
				<td width="15%">&nbsp;</td>
				<td width="85%">
					<form action="list.asp" method="post" id=frmKensaku name=frmKensaku target="fraList" onsubmit="return csjChkTogether();">
					<table border="0" cellpadding="0" cellspacing="0">
						<!--表示件数-->
						<%
						redim xSelected(5)
						select case CStr(Request("hidHoziKensu"))
						case "10"
							xSelected(0) = "selected"
						case "20"
							xSelected(1) = "selected"
						case "50"
							xSelected(2) = "selected"
						case "100"
							xSelected(3) = "selected"
						case "150"
							xSelected(4) = "selected"
						case "200"
							xSelected(5) = "selected"
						case else
							xSelected(1) = "selected"
						end select
						%>
						<tr><td>
							<table>
								<tr>
									<td width="70">表示件数</td>
									<td>
										<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
											<option value="10" <%=xSelected(0)%>>10</option>
											<option value="20" <%=xSelected(1)%>>20</option>
											<option value="50" <%=xSelected(2)%>>50</option>
											<option value="100" <%=xSelected(3)%>>100</option>
											<option value="150" <%=xSelected(4)%>>150</option>
											<option value="200" <%=xSelected(5)%>>200</option>
										</select>件&nbsp;
									</td>
								</tr>
							</table>
						</td></tr>
						<!--カテゴリー-->
						<%
						xData = 0
						if CStr(Request("hidHoziCategory")) <> "" then
							xData = Request("hidHoziCategory")
						end if
						%>
						<tr><td>
							<table>								
								<tr>				
									<td width="70">カテゴリー</td>
									<td>
										<select size="1" id="selCategory" name="selCategory" style="WIDTH:200px">
										 <option value="0"></option>
<%
										call csMakeList(agstrCategory,0,1,xData,false,agintCategoryCnt)
%>
										</select>
									</td>
								</tr>				
								
								
							</table>
						</td></tr>
						<% if Session("ComType") = 1 then '管理者のみ表示 
							redim xSelected(5)
							if CStr(Request("hidHoziToukouTaishou")) <> "" then
								xSelected(Request("hidHoziToukouTaishou")) = "selected"
							else
								xSelected(0) = "selected"
							end if
						%>
						<!--投稿対象-->
						<tr><td>
							<table>
								<tr>
									<td width="70">投稿対象</td>
									<td width="200px">
										<select size="1" name="selToukoutaishou" style="WIDTH:100%">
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
							<input type="hidden" name="selToukoutaishou" value="0">
						<% end if %>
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
									<td nowrap width="70">キーワード</td>
									<td nowrap><input type="text" name="txtKeyword" value="<%=xData%>" size="80" maxlength="40">&nbsp;&nbsp;</td>
									<td nowrap>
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
						if CStr(Request("hidHoziKeywordTitle")) = "1" then
							xChecked(0) = "checked"
							xData(0) = 1
						else
							xChecked(0) = ""
							xData(0) = 0				
						end if
						if CStr(Request("hidHoziKeywordNaiyou")) = "1" then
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
									<td width="70">&nbsp</td>
									<td>
										<input type="checkbox" name="chkTitle" value="<%=xData(0)%>" <%=xChecked(0)%>
										onclick="if(this.checked==true){frmKensaku.hidTitle.value=1}else{frmKensaku.hidTitle.value=0}">&nbsp;タイトル&nbsp;&nbsp;
										<input type="hidden" name="hidTitle" value="<%=xData(0)%>">
										<input type="checkbox" name="chkNaiyou" value="<%=xData(1)%>" <%=xChecked(1)%>
										onclick="if(this.checked==true){frmKensaku.hidNaiyou.value=1}else{frmKensaku.hidNaiyou.value=0}">&nbsp;内容&nbsp;&nbsp;
										<input type="hidden" name="hidNaiyou" value="<%=xData(1)%>">
									</td>
								</tr>
							</table>
						</td></tr>
						<!--掲載日-->
						<tr><td>
							<table><tr>
								<td width="70">掲載日</td>
								<td>
									<select name="selKeisaiYFrom">
									<option value="">
									<%
									xData = 0
									if CStr(Request("hidHoziDateFromY")) <> "" then
										xData = Request("hidHoziDateFromY")
									end if
									%>
									<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
									<% if cint(xIdx) = cint(xData) then%>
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
									xData = 0
									if CStr(Request("hidHoziDateFromM")) <> "" then
										xData = Request("hidHoziDateFromM")
									end if
									%>
									<% for xIdx = 1 to 12 %>
									<% if cint(xIdx) = cint(xData) then%>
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
									xData = 0
									if CStr(Request("hidHoziDateFromD")) <> "" then
										xData = Request("hidHoziDateFromD")
									end if
									%>
									<% for xIdx = 1 to 31 %>
									<% if cint(xIdx) = cint(xData) then%>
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
									xData = 0
									if CStr(Request("hidHoziDateToY")) <> "" then
										xData = Request("hidHoziDateToY")
									end if
									%>
									<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
									<% if cint(xIdx) = cint(xData) then%>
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
									xData = 0
									if CStr(Request("hidHoziDateToM")) <> "" then
										xData = Request("hidHoziDateToM")
									end if
									%>
									<% for xIdx = 1 to 12 %>
									<% if cint(xIdx) = cint(xData) then%>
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
									xData = 0
									if CStr(Request("hidHoziDateToD")) <> "" then
										xData = Request("hidHoziDateToD")
									end if
									%>
									<% for xIdx = 1 to 31 %>
									<% if cint(xIdx) = cint(xData) then%>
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
						
						<!--添付資料-->
						<%
						redim xChecked(2)
						select case CStr(Request("hidHoziTemp"))
						case "0"
							xChecked(0) = "checked"
							xData = 0
						case "1"
							xChecked(1) = "checked"
							xData = 1
						case else
							xChecked(2) = "checked"
							xData = 2
						end select
						%>
						<tr><td>
							<table>
								<tr>
									<td width="70">添付資料</td>
									<td>
										<input type="radio" name="rdoTemp" value="1" <%=xChecked(1)%> onclick="frmKensaku.hidTemp.value=this.value;">&nbsp;有り
										<input type="radio" name="rdoTemp" value="0" <%=xChecked(0)%> onclick="frmKensaku.hidTemp.value=this.value;">&nbsp;無し
										<input type="radio" name="rdoTemp" value="2" <%=xChecked(2)%> onclick="frmKensaku.hidTemp.value=this.value;">&nbsp;全て
										<input type="hidden" name="hidTemp" value="<%=xData%>">
									</td>
						<%
						xData = ""
						if CStr(Request("hidHoziJuyo")) <> "" then
							xData = Request("hidHoziJuyo")
						end if
						xChecked = ""
						if CStr(Request("hidHoziJuyo")) = "1" then
							xChecked = "checked"
						end if
						%>
									<td width="70">&nbsp</td>
									<td><input type="checkbox" name="chkJuyo" value="<%=xData%>" <%=xChecked%> onclick="if(this.checked==true){frmKensaku.hidJuyo.value=1}else{frmKensaku.hidJuyo.value=0}">&nbsp;重要メッセージのみ表示</td>
									<input type="hidden" name="hidJuyo" value="<%=xData%>">
								</tr>
							</table>
						</td></tr>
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
								<td width="70">&nbsp</td>
								<td width="280"><input type="checkbox" name="chkSentaku" value="<%=xData%>" <%=xChecked%>
								onclick="if(this.checked==true){frmKensaku.hidSentaku.value=1}else{frmKensaku.hidSentaku.value=0}">&nbsp;検索結果から、さらに絞り込み検索&nbsp;&nbsp;</td>
								<input type="hidden" name="hidSentaku" value="<%=xData%>">
								<td>
									<img src="../Image/button/kensaku.gif" name="btnKensaku" value="検索" WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="検索"
									onclick="if(afChkKensaku()){afSetKensakuJouken();frmKensaku.hidListPhase.value=0;afSetJouken();csSetCookie('hidKensu',frmKensaku.selHyoujiKensuList.value);frmKensaku.submit();}">
								</td>
							 </tr>
						   </table>
						 </td>
					   </tr>
					</table>
					<input type="hidden" name="hidPhase" value="0">	
					<% if CStr(Request("hidListPhase")) = "9" then %>
					<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
					<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
					<% else %>
					<input type="hidden" name="hidRcdNumber" value="0">
					<input type="hidden" name="hidKensakuHoukou" value="0">
					<% end if %>
					<input type="hidden" name="hidKensakuFlg" value="0">				
					<input type="hidden" name="hidHoziJouken" value="<%=Request("hidHoziJouken")%>">
					<input type="hidden" name="hidListPhase" value="<%=Request("hidListPhase")%>">
					<!--遷移からの戻り時、検索条件項目にセットする値↓-->
					<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
					<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
					<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
					<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
					<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
					<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
					<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
					<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
					<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
					<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
					<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
					<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
					<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
					<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
					<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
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
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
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


