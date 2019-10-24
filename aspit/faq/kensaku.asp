<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 問合せ検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/08 Rev 9.9.11 新規作成  by 清家
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>
<%
Dim xSQL				'SQL分
Dim strCnt				'抽出用
Dim strResult()			'SQL実行結果
Dim Userflg				'ユーザ区分(0:ユーザ　1:管理者)
Dim apCnt				'使用業務数
Dim apGyomTbl()			'使用業務データ

	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase

'メイン処理
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(99)
		exit sub
	end if
    '権限チェック
	xSQL =			" select	ユーザID	from M_ユーザ"
	xSQL = xSQL &	" Where		企業CD = "	 & (Session("ComCD"))
	xSQL = xSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
	xSQL = xSQL &	" and		利用者区分 = "	& 1
	Select Case cfMkArraySearchData(xSQL, strCnt, strResult, False)
		'☆エラー
		Case SQL_NG			
			Call csOutputLogTxt(Err.Number, "asMain(kensaku.asp):SQLエラー" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Call cfCloseDatabase
		    Exit Sub
		'☆取得成功(管理者)
		Case SQL_SUCCESS
			Userflg = 1
		'☆取得データなし(ユーザ)
		Case SQL_DATA_NONE
			Userflg = 0
	End Select

	'使用する業務を取得
	call afGetData()
	'検索部のHTML作成
	call asHTML

End Sub
%>
<%
Sub asHTML
'************************************************************************
'*  関数名　　: asHTML
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx		'Index用変数
Dim xChk1		'Checkbox用変数
Dim xChk2
Dim xChk3

Dim xRow		'業務用Row変数
Dim xCol		'業務用Col変数

Dim xGyomTbl	'業務用テーブル
Dim xGyomNumber	'業務用ナンバー
	'Commonjavascript呼び出し
	Call csGetCookie
	Call csSetCookie
	

'javascript関数作成
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//SQL禁則文字チェック
function asFuncIsBlank(txtBox)
{
	var xValue=txtBox.value;
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	txtBox.value=xValue
	if (txtBox.value!=''){
		if (document.frmIchiran.S_Title.checked == false){
			if (document.frmIchiran.S_Naiyo.checked == false){
				if (document.frmIchiran.S_Tokosya.checked == false){
					alert('キーワード入力時は、キーワード検索対象を選択してください。');
					return false; 
				}
			}
		}
	}
return true;
}
//業務
function afSetGyomData(intdata,Cheked)
{	//チェックされた時は単純に追加
	if (Cheked==true){
		if(document.frmIchiran.hidGyom.value==''){
		document.frmIchiran.hidGyom.value=intdata;
		}else{
			document.frmIchiran.hidGyom.value=document.frmIchiran.hidGyom.value + ',' + intdata
		}
	//チェックが外された時は外された業務を検索して排除する。
	}else{
		var xTotalGyom
		var xValue=document.frmIchiran.hidGyom.value.split(",");
		for (i = 0; i < xValue.length; i = i +1){
			if (xValue[i]!=intdata){
				if(xTotalGyom == null){
					xTotalGyom = xValue[i]
				}else{
					xTotalGyom = xTotalGyom + "," + xValue[i]
				}
			}
		}
		if(xTotalGyom!=undefined){
			document.frmIchiran.hidGyom.value=xTotalGyom
		}else{
			document.frmIchiran.hidGyom.value=''
		}
	}
}
//表示件数
function afSetData1()
{	
	document.frmIchiran.hidHyozikensu.value=frmIchiran.selHyozikensu.value;
}

//キーワード入力
function afSetData2()
{
	document.frmIchiran.hidKeyword.value=frmIchiran.S_Keyword.value;
	document.frmIchiran.hidKensakuflg.value=1;
}

//絞込みチェック
function afSetData3(intData)
{
	document.frmIchiran.hidKensakuHoho.value=intData;
}

//回答
function afSetData4(intData)
{
	document.frmIchiran.hidKaito.value=intData;
}

//掲載対象
function afSetData5(intData)
{
	document.frmIchiran.hidKeisai.value=intData;
}

//関連業務チェックボックス用データセット
function afSetChkData(intNo)
{	
	//タイトル
	if (intNo == 1) {
		if (document.frmIchiran.S_Title.checked == true) {
			document.frmIchiran.hidSTitle.value = 1
		} else {
			document.frmIchiran.hidSTitle.value = 0
		}
	}
	//内容
	if (intNo == 2) {
		if (document.frmIchiran.S_Naiyo.checked == true) {
			document.frmIchiran.hidSNaiyo.value = 1
		} else {
			document.frmIchiran.hidSNaiyo.value = 0
		}	
	}
	//投稿者
	if (intNo == 3) {
		if (document.frmIchiran.S_Tokosya.checked == true) {
			document.frmIchiran.hidSTokosya.value = 1
		} else {
			document.frmIchiran.hidSTokosya.value = 0
		}	
	}
	//さらに絞込み検索
	if (intNo == 4) {
		if (document.frmIchiran.S_Sentaku.checked == true) {
			document.frmIchiran.hidSSentaku.value = 1
			var moto = (parent.fraMeisai.document.hiddenSQL?true:false)
			if( moto == true){
				document.frmIchiran.hidSQL1.value = parent.fraMeisai.document.hiddenSQL.hidSQL1.value
			}
		} else {
			document.frmIchiran.hidSSentaku.value = 0
		}	
	}
	//よくある質問
	if (intNo == 5) {
		if (document.frmIchiran.chkYokuaru.checked == true) {
			document.frmIchiran.hidYokuaru.value = 1
		} else {
			document.frmIchiran.hidYokuaru.value = 0
		}	
	}	
}

//Cookie保存
function asSetCookie()
{
	csSetCookie("DefaultKensu",document.frmIchiran.hidHyozikensu.value);
}
//Cookieの値により表示件数セット
function asGetCookie()
{	
	if(csGetCookie("DefaultKensu") == 10) {
	
		document.frmIchiran.hidHyozikensu.value = 10;
		document.frmIchiran.selHyozikensu.selectedIndex = 0;
		
	}else if(csGetCookie("DefaultKensu") == 50 ){
		document.frmIchiran.hidHyozikensu.value = 50;
		document.frmIchiran.selHyozikensu.selectedIndex = 2;
		
	}else if(csGetCookie("DefaultKensu") == 100 ){
	
		document.frmIchiran.hidHyozikensu.value = 100;
		document.frmIchiran.selHyozikensu.selectedIndex = 3;
		
	}else if(csGetCookie("DefaultKensu") == 150 ){
	
		document.frmIchiran.hidHyozikensu.value = 150;
		document.frmIchiran.selHyozikensu.selectedIndex = 4;
		
	}else if(csGetCookie("DefaultKensu") == 200 ){
	
		document.frmIchiran.hidHyozikensu.value = 200;
		document.frmIchiran.selHyozikensu.selectedIndex = 5;
		
	}else {
		document.frmIchiran.hidHyozikensu.value = 20;
		document.frmIchiran.selHyozikensu.selectedIndex = 1;
	}
}
//検索した時の条件を投稿ボタンに保存
function asGetKensakuInfo(){
	document.frmToko.hidGyom.value			=	document.frmIchiran.hidGyom.value
	document.frmToko.hidHyozikensu.value	=	document.frmIchiran.hidHyozikensu.value
	document.frmToko.hidKeyword.value		=	document.frmIchiran.hidKeyword.value
	document.frmToko.hidSSentaku.value		=	document.frmIchiran.hidSSentaku.value
	document.frmToko.hidSQL1.value			=	document.frmIchiran.hidSQL1.value
	document.frmToko.hidKensakuJoken.value	=	document.frmIchiran.hidKensakuJoken.value
	document.frmToko.hidKensakuHoho.value	=	document.frmIchiran.hidKensakuHoho.value
	document.frmToko.hidUserflg.value		=	document.frmIchiran.hidUserflg.value
	document.frmToko.hidKaito.value			=	document.frmIchiran.hidKaito.value
	document.frmToko.hidKeisai.value		=	document.frmIchiran.hidKeisai.value
	document.frmToko.hidSTitle.value		=	document.frmIchiran.hidSTitle.value
	document.frmToko.hidSNaiyo.value		=	document.frmIchiran.hidSNaiyo.value
	document.frmToko.hidSTokosya.value		=	document.frmIchiran.hidSTokosya.value
	document.frmToko.hidYokuaru.value		=	document.frmIchiran.hidYokuaru.value
	document.frmToko.hidKensakuflg.value	=	document.frmIchiran.hidKensakuflg.value
}

//検索ﾎﾞﾀﾝ押下時ﾁｪｯｸ＆値ｾｯﾄ処理
function csjChkSet(){

	if(asFuncIsBlank(document.frmIchiran.S_Keyword)){
		afSetData2();
		asSetCookie();
		asGetKensakuInfo();
		return true;
	}else{
		return false;
	}
}

//-->
</script>
<%if Userflg = 1 then%>
	<%if Request("hidKensakuflg") = "1" then%>
	<body style="margin:0px;" onload="asGetCookie(),frmIchiran.submit();">
	<%else%>
	<body style="margin:0px;" onload="asGetCookie()">
	<%end if%>
<%else%>
	<%if Request("hidKensakuflg") = "1" then%>
	<body style="margin:0px;" onload="frmIchiran.submit();">
	<%else%>
	<body style="margin:0px;">
	<%end if%>
<%end if%>
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr>
		<td>
			<img Src="../Image/header/FAQ.gif" WIDTH="776" HEIGHT="55">
		</td>
	</tr>
	<tr>
		<td>
			<table width="750" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<form action="../portal/default.asp" method="post" name="frmDefault" target="_parent">
						<td width="15%" align="left">	
							&nbsp;&nbsp;<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85">
						</td>
					</form>
				</tr>
			</table>
		</td>
	</tr>
</table>
<table border="0" cellspacing="0" cellpadding="0" width="750px">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return csjChkSet();">
<%if Userflg = 1 then%>
		<tr height="28px">
			<td width="100px">&nbsp;</td>
			<td width="100px">表示件数</td>
			<td>
				<select name="selHyozikensu" style="width:px;" onchange="afSetData1();">
					<option name="Ken10" value="10">10</option>
					<option name="Ken20" value="20">20</option>
					<option name="Ken50" value="50">50</option>
					<option name="Ken100" value="100">100</option>
					<option name="Ken150" value="150">150</option>
					<option name="Ken200" value="200">200</option>
				</select>件
			</td>			
		</tr>
<%end if%>
<%
	xGyomTbl=split(Replace(Request("hidGyom")," ",""),",")
	xGyomNumber=ubound(xGyomTbl)+1
%>
		<tr>
			<td width="100px">&nbsp;</td>
			<td width="100px" valign="top">関連業務</td>
			<td>
				<table border="0" cellpadding="0" style="margin-top:-6px;">
				<%	for xRow=0 to int((apCnt-1)/5)%>
						<tr height="22px">
				<%		for xCol=0 to 4	
							if xRow*5+xCol < apCnt then	
				%>
							<%
							'■Chkboxにチェックを付ける。
							xChk1=""
							xIdx=0
							Do until xidx=xGyomNumber
								if cstr(xGyomTbl(xidx))=cstr(apGyomTbl(0,xRow*5+xCol)) then
									xChk1="checked"
								end if
								xIdx=xIdx+1
							loop
							%>
							<td width="20%">
								<input type="checkbox" value="<%=apGyomTbl(0,xRow*5+xCol)%>" name="chkGyom" onclick="afSetGyomData(this.value,this.checked)" <%=xChk1%>><%=apGyomTbl(1,xRow*5+xCol)%>
							</td>
				<%
							else	%>
								<td width="20%">&nbsp;</td>
							<%
							end if	%>
				<%		next	%>
						</tr>
				<%	next	%>
				</table>
			</td>
		</tr>
		<%'■よくある質問■%>

		<tr height="22px">
			<td width="100px">&nbsp;</td>
			<td width="100px">よくある質問</td>
			<%
			if Trim(Request("hidYokuaru"))="1" then
				xChk1="checked"
			else
				xChk1=""
			end if
			%>
			<td>
				<input type="checkbox" value="<%=1%>" <%=xChk1%> onclick="afSetChkData(5);" name="chkYokuaru">掲載
			</td>
		</tr>
		<%'■キーワード■%>
		<%
			if Trim(Request("hidKensakuHoho"))="0" then
				xChk1="checked"
				xChk2=""
			else
				xChk1=""
				xChk2="checked"
			end if
		%>
		
		<tr>
			<td width="100px">&nbsp;</td>
			<td width="100px">キーワード</td>
			<td>
				<table cellspacing="0" cellpadding="0" border="0">
					<tr>
						<td>&nbsp;<input type="text" name="S_Keyword" size="46" maxlength="40" value="<%=Request("hidKeyword")%>"onchange="afSetData2();">&nbsp;&nbsp;</td>
						<td><input type="radio" name="rdoJoken" value="0" onclick="afSetData3(0)" <%=xChk1%>>AND&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
						<td><input type="radio" name="rdoJoken" value="1" onclick="afSetData3(1)" <%=xChk2%>>OR&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
					</tr>
				</table>
			</td>
		</tr>
		<%'■検索対象■%>
		<%
				select case Trim(Request("hidSTitle"))
					case "1" 
						xChk1 = "checked"
					case else
						xChk1 = ""
				end select
				
				select case Trim(Request("hidSNaiyo"))
					case "1" 
						xChk2 = "checked"
					case else
						xChk2 = ""
				end select
				
				select case Trim(Request("hidSTokosya"))
					case "1" 
						xChk3 = "checked"
					case else
						xChk3 = ""
				end select			
		%>
		<tr>
			<td width="100px">&nbsp;</td>
			<td width="80px">&nbsp;</td>
			<td>
				<table cellspacing="0" cellpadding="0" border="0">
					<tr>
					<td><input type="checkbox" name="S_Title" value="0" onclick="afSetChkData(1)" <%=xChk1%>>タイトル&nbsp;&nbsp;</td>				
					<td><input type="checkbox" name="S_Naiyo" value="0" onclick="afSetChkData(2)" <%=xChk2%>>内容&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>				
					<td><input type="checkbox" name="S_Tokosya" value="0" onclick="afSetChkData(3)" <%=xChk3%>>投稿者&nbsp;&nbsp;</td>						
					</tr>
				</table>
			</td>
		</tr>
		<%if Userflg = 1 then%>
		<%
			if Trim(Request("hidKaito"))="1" then
				xChk1=""
				xChk2="checked"
				xChk3=""
			elseif Trim(Request("hidKaito"))="2" then
				xChk1=""
				xChk2=""
				xChk3="checked"
			else
				xChk1="checked"
				xChk2=""
				xChk3=""
			end if
		%>
		<tr>
			<td align="left" width="100px">&nbsp;</td>
			<td align="left" width="80px">回答</td>
			<td>
				<table cellspacing="0" cellpadding="0" border="0">
					<td><input type="radio" name="rdoKaito" value="0" <%=xChk1%> onclick="afSetData4(0)">全て&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
					<td><input type="radio" name="rdoKaito" value="1" <%=xChk2%> onclick="afSetData4(1)">有り&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
					<td><input type="radio" name="rdoKaito" value="2" <%=xChk3%> onclick="afSetData4(2)">無し&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
				</table>
			</td>
		</tr>
		<%
			if Trim(Request("hidKeisai"))="1" then
				xChk1=""
				xChk2="checked"
				xChk3=""
			elseif Trim(Request("hidKeisai"))="2" then
				xChk1=""
				xChk2=""
				xChk3="checked"
			else
				xChk1="checked"
				xChk2=""
				xChk3=""
			end if
		%>
		<tr>
			<td align="left" width="100px">&nbsp;</td>
			<td align="left" width="80px">掲載対象</td>
			<td>
				<table cellspacing="0" cellpadding="0" border="0">
					<td><input type="radio" name="rdokeisai" value="0" <%=xChk1%> onclick="afSetData5(0)">全て&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
					<td><input type="radio" name="rdokeisai" value="1" <%=xChk2%> onclick="afSetData5(1)">管理者&nbsp;&nbsp;&nbsp;&nbsp;</td>
					<td><input type="radio" name="rdokeisai" value="2" <%=xChk3%> onclick="afSetData5(2)">一般&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
				</table>
			</td>
		</tr>	
		<%end if%>
		<tr>
			<td width="100px">&nbsp;</td>
			<td width="80px">&nbsp;</td>
			<td>
				<table cellspacing="0" cellpadding="0" border="0">
					<tr>
						<td>
							<input type="checkbox" name="S_Sentaku" value="0" onclick="afSetChkData(4);">
							検索結果から、さらに絞り込み検索&nbsp;&nbsp;
						</td>
						<td width="200px">
<!--							<img src="../Image/button/kensaku.gif" name="search" onclick="if(asFuncIsBlank(S_Keyword)){afSetData2(),asSetCookie(),asGetKensakuInfo(),document.frmIchiran.submit();}" alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">-->
							<img src="../Image/button/kensaku.gif" name="search" onclick="if(csjChkSet()==true){document.frmIchiran.submit();}" alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
						</td>
						<%if Userflg = 1 then%>
						<td>
<!--							<img src="../Image/button/toukou.gif" name="search" onclick="if(asFuncIsBlank(S_Keyword)){document.frmToko.submit()}" alt="投稿" value="投稿" WIDTH="85" HEIGHT="27" style="cursor:hand">-->
							<img src="../Image/button/toukou.gif" name="search" onclick="document.frmToko.submit();" alt="投稿" value="投稿" WIDTH="85" HEIGHT="27" style="cursor:hand">
						</td>
						<%end if%>
					</tr>
				</table>
			</td>
		</tr>
		<!--次画面渡し用-->
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidHyozikensu">
		<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
		<input type="hidden" name="hidKensakuHoho"  value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidUserflg" value="<%=Userflg%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
		<!--次画面渡し用-->
	</form>
	<!--新規投稿用フォーム-->
	<form action="Toukou.asp?hidphase=0" method="post" name="frmToko" target="_parent">
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidHyozikensu">
		<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
		<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidUserflg" value="<%=Request("hidUserflg")%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
	</form>
	
</table>
</body>
</html>
<%
End Sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 使用業務一覧取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql
	xSql = " SELECT distinct KN_業務一覧.業務CD,KN_業務一覧.業務名称 FROM KN_業務一覧"
	if Userflg = 0 then
	'修正後
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSql = xSql & " ORDER BY KN_業務一覧.業務CD"
	select case cfMkArraySearchData(xSql,apCnt,apGyomTbl,false)
	case SQL_SUCCESS
	case else
	'エラー
	end select
	
	afGetData = true
end function
%>