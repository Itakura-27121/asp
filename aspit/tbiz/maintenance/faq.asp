<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maintenance/FAQ.asp
'*  版数　　　　　: 001
'*  機能概要　　　: FAQのメンテ画面
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrFAQBunrui()
	Dim apintFAQBunruiCnt
	Dim apstrFAQ()
	Dim apintFAQCnt
	
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = cfSetDateTime()
	apintErrorFlg = 0
	apintUpdateFlg  = trim(request("hidUpdateFlg"))
	
	select case trim(request("hidPhase"))
	case "1" 

		if apintUpdateFlg = "1" then
			'更新
			call afUpdate() 
		else
			'登録
			call afInsert() 
		end if
	end select

	'FAQ分類取得
	if afGetFAQBunrui() = false then
		exit sub
	end if

	'FAQ取得
	if afGetFAQ() = false then
		exit sub
	end if	

	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afInsert()
'************************************************************************
'*  関数名　　: afInsert() 
'*  機能概要　: 登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt

	on error resume next
	
	afInsert = false

	'CD取得
	xSql="select isnull(max(管理CD),0) + 1 from BZ_品質管理FAQ詳細 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afInsert(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		exit function 
	case SQL_SUCCESS
	case SQL_DATA_NONE
	end select

	xSql="insert into BZ_品質管理FAQ詳細 ("
	xSql = xSql & "分類CD,管理CD,質問内容,回答内容,表示ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") values ("
	xSql = xSql & request("selFAQBunruiCd") & "," & xTemp(0,0) & ","
	xSql = xSql & "'" & request("txtQuestion") & "','" & request("txtAnswer") & "',"
	xSql = xSql & request("rdoDisp") & ",'','" & apstrSysDate & "')"
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afInsert(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	else
		'成功時→新規登録モードで開く
		apintUpdateFlg = 0		
	end if


end function
%>
<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate() 
'*  機能概要　: 更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xRyokin

	on error resume next
	
	afUpdate = false

	
	xSql="update BZ_品質管理FAQ詳細 set "
	xSql = xSql & " 分類CD=" & request("selFAQBunruiCd") 
	xSql = xSql & ",管理CD=" & request("hidFAQCd")
	xSql = xSql & ",質問内容='" & request("txtQuestion") & "'"
	xSql = xSql & ",回答内容='" & request("txtAnswer") & "'"
	xSql = xSql & ",表示ﾌﾗｸﾞ=" & request("rdoDisp")	
	xSql = xSql & ",ﾕｰｻﾞID=''"
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	xSql = xSql & "where 管理CD=" & request("hidFAQCd") 
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afUpdate(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	else
		'成功時→新規登録モードで開く
		apintUpdateFlg = 0					
	end if
	
	afUpdate = true
end function
%>
<%
function afGetFAQBunrui()
'************************************************************************
'*  関数名　　: afGetFAQBunrui() 
'*  機能概要　: 表示分類取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
	afGetFAQBunrui = false
		
	'FAQ分類
	xSql="select 分類CD,分類名 from M_品質管理FAQ分類 "

	Select Case cfMkArraySearchData(xSql,apintFAQBunruiCnt,apstrFAQBunrui,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetFAQBunrui(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("FAQ分類マスタが登録されていません（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetFAQBunrui = true

end function
%>
<%
function afGetFAQ()
'************************************************************************
'*  関数名　　: afGetFAQ() 
'*  機能概要　: 表示分類取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	afGetFAQ = false
		
	'FAQ分類
	xSql = "select M_品質管理FAQ分類.分類CD,分類名,管理CD,質問内容,回答内容,表示ﾌﾗｸﾞ, "
	xSql = xSql & " case when 表示ﾌﾗｸﾞ=1 then '表示' else '非表示' end "
	xSql = xSql & " from BZ_品質管理FAQ詳細"
	xSql = xSql & " left join M_品質管理FAQ分類 "
	xSql = xSql & "   on BZ_品質管理FAQ詳細.分類CD=M_品質管理FAQ分類.分類CD"
	if request("selHyojiFAQBunruiCd") <> "" and request("selHyojiFAQBunruiCd") <> "NOSELECT" then
		xSql = xSql & " where M_品質管理FAQ分類.分類CD=" & request("selHyojiFAQBunruiCd")
	end if

	Select Case cfMkArraySearchData(xSql,apintFAQCnt,apstrFAQ,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetFAQ(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	case SQL_SUCCESS
	end select
	
	afGetFAQ = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xBunruiCd
Dim xFAQCd
Dim xQuestion
Dim xAnswer
Dim xDisp

'項目セット
if trim(apintUpdateFlg) = "1" or apintErrorFlg <>0 then
	
	xBunruiCd = request("selFAQBunruiCd")
	xFAQCd = request("hidFAQCd")
	xQuestion = request("txtQuestion")
	xAnswer = request("txtAnswer")
	xDisp = request("rdoDisp")
else	
	xBunruiCd= request("selHyojiFAQBunruiCd")
end if


%>
<%select case apintErrorFlg %>
<%case 1 %>
<body onload="alert('登録・更新処理が失敗しました')" leftmargin="10px">
<%case else %>
<body leftmargin="10px">
<%end select%>
<form action="FAQ.asp" method="POST" name="frmContent" target="fraContent" onsubmit="return false">
<table height="10px">
	<tr>
		<td><img src="../image/indexBlue.gif" width="10px" height="20px"></td>
		<td class="fontTitle">FAQ管理</td>
	</tr>
	<tr>
		<td></td>
		<td class="fontComment">FAQ画面のメンテナンスを行います。<br>
			<hr width="700px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>
<table height="100%" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>

<table class="tblShinki">
	<tr><td>&nbsp;
		<a href="javascript:afjShikiMode()">
			新規登録
		</a>			
	&nbsp;</td></tr>
</table>
<table height="5px"><tr><td></td></tr></table><%'横ブランク%>
<table width="400px" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="100px">表示分類</td>
		<td class="tdFieldBlue">
			<select name="selHyojiFAQBunruiCd" style="width:100%" 
			 onchange="frmContent.hidUpdateFlg.value=0;frmContent.submit()">
				<option value="NOSELECT">--選択なし--</option>
				<%call csMakeList(apstrFAQBunrui,0,1,request("selHyojiFAQBunruiCd"),false,apintFAQBunruiCnt)%>
			</select>
		</td>
	</tr>	
</table>
<table height="10px"><tr><td></td></tr></table><%'横ブランク%>
<!--一覧-->
<table width="720px" class="tblBase">
	<tr align="center">
		<td class="tdHeadGray" width="160px">分類</td>
		<td class="tdHeadGray" width="250px">質問内容</td>
		<td class="tdHeadGray" width="250px">回答内容</td>
		<td class="tdHeadGray" width="60px">表示</td>
	</tr>
</table>
</div>		
<div id="Layer_List" style="position:relative; width:740px; height:203px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow-y:scroll;">
	<table width="720px" class="tblBase">
		<%for xIdx = 0 to apintFAQCnt-1%>
		<tr>
			<td class="tdFieldWhite" width="160px" align="center"><%=apstrFAQ(1,xIdx)%></td>
			<td class="tdFieldWhite" width="250px" valign="top">
				<a href="javascript:asjUpdateMode(
							'<%=apstrFAQ(0,xIdx)%>',
							'<%=apstrFAQ(2,xIdx)%>',
							'<%=replace(replace(replace(replace(apstrFAQ(3,xIdx),chr(13),"\n"),"""","&quot;"),"\","\\"),"\\n","\n")%>',
							'<%=replace(replace(replace(apstrFAQ(4,xIdx),chr(13),"\n"),"\","\\"),"\\n","\n")%>',
							'<%=apstrFAQ(5,xIdx)%>');">
					<%if lenb(apstrFAQ(3,xIdx))> 70 then %>
					<%=leftb(apstrFAQ(3,xIdx),70)%>･･･
					<%else%>
					<%=apstrFAQ(3,xIdx)%>
					<%end if%>
				</a>
			</td>
			<td class="tdFieldWhite" width="250px" valign="top">
				<%if lenb(apstrFAQ(4,xIdx))> 70 then %>
				<%=leftb(apstrFAQ(4,xIdx),70)%>･･･
				<%else%>
				<%=apstrFAQ(4,xIdx)%>
				<%end if%>
			</td>
			<td class="tdFieldWhite" width="60px" align="center"><%=apstrFAQ(6,xIdx)%></td>
		</tr>		
		<%next%>		
	</table>
</div>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<!--入力部-->
<table width="720px" class="tblBase">
	<tr>
		<input type="hidden" name="hidFAQCd" value="<%=xFAQCd%>">
		<td class="tdHeadBlue" width="180px" valign="middle">分類</td>
		<td class="tdFieldBlue">
			<select name="selFAQBunruiCd" style="width:100%">
				<%call csMakeList(apstrFAQBunrui,0,1,xBunruiCd,false,apintFAQBunruiCnt)%>
			</select>		
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px" valign="middle">質問内容</td>
		<td class="tdFieldBlue">
			<textarea name="txtQuestion" style="width:100%;height:62px"><%=xQuestion%></textarea>
		</td>		
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px" valign="middle">回答内容</td>
		<td class="tdFieldBlue">
			<textarea name="txtAnswer" style="width:100%;height:62px"><%=xAnswer%></textarea>
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px" valign="middle">表示</td>
		<td class="tdFieldBlue">	
			<%if trim(xDisp)<>"0" then%>
			<input type="radio" name="rdoDisp" value="1" checked>表示
			<input type="radio" name="rdoDisp" value="0">非表示		
			<%else%>
			<input type="radio" name="rdoDisp" value="1">表示
			<input type="radio" name="rdoDisp" value="0" checked>非表示
			<%end if%>			
		</td>
	</tr>	
</table>	
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>

<table width="720px">
<%if apintUpdateFlg <> "1" then%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgResetT" src="../image/btnReset.gif" width="100px" height="25px" onclick="reset()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgResetT,'btnResetOn')" onMouseOut="asjMouseEvent(imgResetT,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgInsert" src="../image/btnInsert.gif" width="100px" height="35px" onclick="afjJikko()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgInsert,'btnInsertOn')" onMouseOut="asjMouseEvent(imgInsert,'btnInsert')">
		</td>
	</tr>
<%else%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgResetT" src="../image/btnReset.gif" width="100px" height="25px" onclick="reset()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgResetT,'btnResetOn')" onMouseOut="asjMouseEvent(imgResetT,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgUpdate" src="../image/btnUpdateS.gif" width="100px" height="35px" onclick="afjJikko()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdateS')">
		</td>
	</tr>
<%end if%>	
</table>

<input type="hidden" name="hidPhase" value="0">
<input type="hidden" name="hidUpdateFlg" value="<%=apintUpdateFlg%>">
</form>
<script Language="JavaScript">
<!--

//登録・更新 実行
function afjJikko(){

	if (asFuncIsBlank(frmContent.txtQuestion,"質問内容")==false){return false};
	if (asFuncIsBlank(frmContent.txtAnswer,"回答内容")==false){return false};
	if (csFuncChkLength(frmContent.txtQuestion,250)==false){return false};
	if (csFuncChkLength(frmContent.txtQuestion,250)==false){return false};
	
	frmContent.hidPhase.value=1;
	frmContent.submit()
}

//更新モードへ
function asjUpdateMode(vBunruiCd,vFAQCd,vQuestion,vAnswer,vDisp){
	frmContent.hidUpdateFlg.value=1;
	frmContent.selFAQBunruiCd.value=vBunruiCd;
	frmContent.hidFAQCd.value=vFAQCd;
	frmContent.txtQuestion.value=vQuestion;
	frmContent.txtAnswer.value=vAnswer;
	if (vDisp==1){
		frmContent.rdoDisp[0].checked =true;
	}else{
		frmContent.rdoDisp[1].checked =true;
	}
	frmContent.submit();
}	

//新規登録モードへ
function afjShikiMode(){
	frmContent.hidUpdateFlg.value=0;
	frmContent.selFAQBunruiCd.value=''
	frmContent.hidFAQCd.value=''
	frmContent.txtQuestion.value=''
	frmContent.txtAnswer.value=''
	frmContent.rdoDisp[0].checked =true;
	frmContent.submit();
}


//コマンドボタン動作処理
function asjImageKensa(vFlg){
	document.imgKensa.src="image/menuKensa" + vFlg + ".gif"
}

function asFuncIsBlank(txtBox,xName)
{
	var xValue=txtBox.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	
	txtBox.value = xValue;
		
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	
	<%'ブランクチェック%>
	if (xValue == "") {	
		alert(xName + "を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	return true;
}
//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}
<% 
call csFuncIsBlank 
call csFuncChkLength
%>

//-->
</script>

</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>