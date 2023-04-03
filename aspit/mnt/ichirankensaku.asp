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
'*  ファイル名　  : ichirankensaku.asp
'*  機能概要　　　: 会員情報検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*  　　　　　　  : 2009/09/01 Rev 9.9.1  項目追加  by Seike
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<%
Dim agSuperUserKbn		'ｽｰﾊﾟｰ管理者区分(0:通常 1:ｽｰﾊﾟｰ)
Dim agstrEigyoTanto()	'ASPIT営業担当者
Dim agintEigyoTantoCnt	'ASPIT営業担当者数

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "asMain(ichirankensaku.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if

	'スーパー管理者判定
	agSuperUserKbn = Request("hidSuperUser")
	
	'ASPIT営業担当者取得
	if not afGetEigyoTantoData then exit sub

	'検索画面表示
	call asHTML()

End Sub
%>
	
<%
Function afGetEigyoTantoData()
'************************************************************************
'*  関数名　　: Function afGetEigyoTantoData() 
'*  版数　　　: 001
'*  機能概要　: ASPIT営業担当者取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xTemp
	
	afGetEigyoTantoData = false
	
	xSql = " SELECT 担当者CD, 担当者氏名 FROM M_営業担当者 "
	xSql = xSql & "ORDER BY 優先順位,担当者氏名,担当者CD"
	select case cfMkArraySearchData(xSql,agintEigyoTantoCnt,agstrEigyoTanto,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetEigyoTantoData(ichirankensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintEigyoTantoCnt = 0
	end select

	afGetEigyoTantoData = true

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
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1  項目追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx
Dim xChk1
Dim xChk2
Dim xChk3
Dim xChk4
Dim xChk5
Dim xChk6
Dim xChk7

	Call csGetCookie
	Call csSetCookie

%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function asFuncIsBlank(txtBox)
{
	var xValue=txtBox.value;
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	txtBox.value=xValue
	if (txtBox.value!=''){
		if ((document.frmIchiran.S_Gkigyo.checked == false)
		 && (document.frmIchiran.S_Torihiki.checked == false)
		 && (document.frmIchiran.S_Meka.checked == false)
		 && (document.frmIchiran.S_Tenpo.checked == false)
		 && (document.frmIchiran.S_Eigyo.checked == false)
		 && (document.frmIchiran.S_User.checked == false)
		 && (document.frmIchiran.S_Seikyu.checked == false)) {
			alert('キーワード入力時は、キーワード検索対象を選択してください。');
			return false;
		}
	}
return true;
}

//営業担当選択
function afSetData(intSP)
{
	document.frmIchiran.hidEigyoTanto.value=frmIchiran.selEigyoTanto.value;
}
//キーワード入力
function afSetData2(intSP)
{
	document.frmIchiran.hidKeyword.value=frmIchiran.S_Keyword.value;
}
//表示対象
function afSetData3(intData, intSP)
{
	document.frmIchiran.hidHyojiTaisyo.value=intData;
}
//Rev9.9.1 add
//表示件数
function afSetData4(intSP)
{	
	document.frmIchiran.hidHyozikensu.value=frmIchiran.selHyozikensu.value;
}
//絞込みチェック
function afSetData5(intData, intSP)
{
	document.frmIchiran.hidKensakuHoho.value=intData;
}
//by Seike
//チェックボックス用データセット
function afSetChkData(intNo, intSP)
{
	//外食企業
	if (intNo == 1) {
		if (document.frmIchiran.S_Gkigyo.checked == true) {
			document.frmIchiran.hidSGkigyo.value = 1
		} else {
			document.frmIchiran.hidSGkigyo.value = 0
		}
	}
	//取引先
	if (intNo == 2) {
		if (document.frmIchiran.S_Torihiki.checked == true) {
			document.frmIchiran.hidSTorihiki.value = 1
		} else {
			document.frmIchiran.hidSTorihiki.value = 0		
		}	
	}
	//メーカー
	if (intNo == 3) {
		if (document.frmIchiran.S_Meka.checked == true) {
			document.frmIchiran.hidSMeka.value = 1
		} else {
			document.frmIchiran.hidSMeka.value = 0		
		}	
	}
	//店舗
	if (intNo == 4) {
		if (document.frmIchiran.S_Tenpo.checked == true) {
			document.frmIchiran.hidSTenpo.value = 1
		} else {
			document.frmIchiran.hidSTenpo.value = 0		
		}	
	}
	//営業所
	if (intNo == 5) {
		if (document.frmIchiran.S_Eigyo.checked == true) {
			document.frmIchiran.hidSEigyo.value = 1
		} else {
			document.frmIchiran.hidSEigyo.value = 0		
		}	
	}
	//請求のみ利用
	if (intNo == 8) {
		document.frmIchiran.hidSSeikyu.value = (document.frmIchiran.S_Seikyu.checked) ? 1 : 0;
	}
	//ユーザ
	if (intNo == 6) {
		if (document.frmIchiran.S_User.checked == true) {
			document.frmIchiran.hidSUser.value = 1
		} else {
			document.frmIchiran.hidSUser.value = 0		
		}	
	}

	//さらに絞込み検索
	if (intNo == 7) {
		if (document.frmIchiran.S_Sentaku.checked == true) {
			document.frmIchiran.hidSSentaku.value = 1
			var moto = (parent.fraMeisai.document.userdata?true:false)
			if( moto == true){
				document.frmIchiran.hidSQL1.value=parent.fraMeisai.document.userdata.hidSQL1.value
			}

		} else {
			document.frmIchiran.hidSSentaku.value = 0
		}	
	}
}
//クッキー値を取得
function asSetCookie()
{
	csSetCookie("DefaultKensu",document.frmIchiran.hidHyozikensu.value);
}
//クッキー値のセット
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
function asGetKensakuInfo(intSP){
		document.frmUserAdd.hidEigyoTanto.value			=	document.frmIchiran.hidEigyoTanto.value
		document.frmUserAdd.hidKeyword.value	=	document.frmIchiran.hidKeyword.value
		document.frmUserAdd.hidKensakuHoho.value		=	document.frmIchiran.hidKensakuHoho.value
		document.frmUserAdd.hidSGkigyo.value		=	document.frmIchiran.hidSGkigyo.value
		document.frmUserAdd.hidSTorihiki.value			=	document.frmIchiran.hidSTorihiki.value
		document.frmUserAdd.hidSMeka.value	=	document.frmIchiran.hidSMeka.value
		document.frmUserAdd.hidSTenpo.value	=	document.frmIchiran.hidSTenpo.value
		document.frmUserAdd.hidSEigyo.value		=	document.frmIchiran.hidSEigyo.value
		document.frmUserAdd.hidSUser.value		=	document.frmIchiran.hidSUser.value
		document.frmUserAdd.hidSSeikyu.value		=	document.frmIchiran.hidSSeikyu.value
		document.frmUserAdd.hidHyojiTaisyo.value		=	document.frmIchiran.hidHyojiTaisyo.value
		document.frmUserAdd.hidSSentaku.value		=	document.frmIchiran.hidSSentaku.value
		document.frmUserAdd.hidKensakuJoken.value		=	document.frmIchiran.hidKensakuJoken.value
		document.frmUserAdd.hidSuperUser.value		=	document.frmIchiran.hidSuperUser.value
		document.frmUserAdd.hidSQL1.value		=	document.frmIchiran.hidSQL1.value
	//SPユーザの時
	if(intSP=='1'){
		document.frmKigyoEdit.hidEigyoTanto.value			=	document.frmIchiran.hidEigyoTanto.value
		document.frmKigyoEdit.hidKeyword.value	=	document.frmIchiran.hidKeyword.value
		document.frmKigyoEdit.hidKensakuHoho.value		=	document.frmIchiran.hidKensakuHoho.value
		document.frmKigyoEdit.hidSGkigyo.value		=	document.frmIchiran.hidSGkigyo.value
		document.frmKigyoEdit.hidSTorihiki.value			=	document.frmIchiran.hidSTorihiki.value
		document.frmKigyoEdit.hidSMeka.value	=	document.frmIchiran.hidSMeka.value
		document.frmKigyoEdit.hidSTenpo.value	=	document.frmIchiran.hidSTenpo.value
		document.frmKigyoEdit.hidSEigyo.value		=	document.frmIchiran.hidSEigyo.value
		document.frmKigyoEdit.hidSUser.value		=	document.frmIchiran.hidSUser.value
		document.frmKigyoEdit.hidSSeikyu.value		=	document.frmIchiran.hidSSeikyu.value
		document.frmKigyoEdit.hidHyojiTaisyo.value		=	document.frmIchiran.hidHyojiTaisyo.value
		document.frmKigyoEdit.hidSSentaku.value		=	document.frmIchiran.hidSSentaku.value
		document.frmKigyoEdit.hidKensakuJoken.value		=	document.frmIchiran.hidKensakuJoken.value
		document.frmKigyoEdit.hidSuperUser.value		=	document.frmIchiran.hidSuperUser.value
		document.frmKigyoEdit.hidSQL1.value		=	document.frmIchiran.hidSQL1.value
	}
}

//検索ﾎﾞﾀﾝ押下時ﾁｪｯｸ＆値ｾｯﾄ関数
function csjKensakuChkSet(){
	if(asFuncIsBlank(document.frmIchiran.S_Keyword)==false){return false;}

	document.frmIchiran.hidKensakuJoken.value=1;
	asSetCookie();
	asGetKensakuInfo(<%=agSuperUserKbn%>);	
	return true;
}

//-->
</script>
<body style="margin:0px;" onload="asGetCookie(),document.frmIchiran.submit()">
	<table cellspacing="0" cellpadding="0" border="0" width="750">
		<tr>
			<td>
				<img Src="../image/header/mnt-i.gif" WIDTH="776" HEIGHT="55">
			</td>
		</tr>
		<tr>
			<td width="100%">&nbsp;</td>
		</tr>
		<tr>
			<td>
				<table width="750" border="0" cellspacing="0" cellpadding="0"> 
					<tr>
						<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmDefault" target="_parent">
							<td width="15%" align="center">	
								<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85">
							</td>
						</form>
						<form action="meisai.asp" method="post" id="form2" name="frmUserAdd" target="_parent">
							<td align="right" width="85%&quot;">
								<input type="image" src="../Image/button/user-tuika.gif" name="add" alt="ユーザの追加" value="追加" WIDTH="104" height="27">
							</td>
							<input type="hidden" name="hidPhase" value="new">
							<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
							<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
							<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
							<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
							<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
							<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
							<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
							<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
							<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
							<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
							<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
							<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
							<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
							<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
							<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
							<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
							<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
						</form>
					</tr>
					<% if agSuperUserKbn = "1" then	'ｽｰﾊﾟｰ管理者の場合のみ表示 %>
					<tr>
					<td width="15%"></td>
						<form action="codehenkou.asp" method="post" name="frmKigyoEdit" target="_parent">
							<td align="right" width="85%&quot;">
								<input type="image" src="../Image/button/kigyocd_edit.gif" name="super" alt="管理者企業コードの変更" value="変更" WIDTH="104" HEIGHT="28">
							</td>
							<input type="hidden" name="hidPhase" value="new">
							<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
							<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
							<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
							<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
							<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
							<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
							<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
							<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
							<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
							<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
							<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
							<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
							<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
							<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
							<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
							<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
							<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
						</form>
					</tr>
					<% end if %>
				</table>
			</td>
		</tr>
	</table>
	<table border="0" cellspacing="0" cellpadding="0" width="750px" style="td:width:50px;">
		<form action="ichiranmeisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return csjKensakuChkSet();">
			<tr HEIGHT="25">
				<!--Rev9.9.1-->
				<td nowrap width="18%" align="center" valign="middle">
					表示件数
				</td>
				<td nowrap width="*">
					<%
					xChk1=""
					xChk2=""
					xChk3=""
					xChk4=""
					xChk5=""
					xChk6=""
					select case Trim(Request("hidHyozikensu"))
						case "10"
							xChk1="selected"
						case "20"
							xChk2="selected"
						case "50"
							xChk3="selected"
						case "100"
							xChk4="selected"
						case "150"
							xChk5="selected"
						case "200"
							xChk6="selected"
					end select
					%>
					<select name="selHyozikensu" style="width:50px;" onchange="afSetData4(<%=agSuperUserKbn%>);asSetCookie();">
						<option name="Ken10" value=10 <%=xChk1%>>10</option>
						<option name="Ken20" value=20 <%=xChk2%>>20</option>
						<option name="Ken50" value=50 <%=xChk3%> >50</option>
						<option name="Ken100" value=100 <%=xChk4%> >100</option>
						<option name="Ken150" value=150 <%=xChk5%> >150</option>
						<option name="Ken200" value=200 <%=xChk6%> >200</option>
					</select>件
				</td>
			</tr>
			<!--by Seike-->
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					営業担当
				</td>
				<td width="*">
					<select name="selEigyoTanto" style="width:366px;" onchange="afSetData(<%=agSuperUserKbn%>)">
						<option value="NOSELECT" selected>選択なし</option>
						<% if agintEigyoTantoCnt > 0 then %>
							<% for xIdx = 0 to agintEigyoTantoCnt-1 %>
								<% if cstr(Trim(Request("hidEigyoTanto"))) = cstr(agstrEigyoTanto(0,xIdx)) then %>
									<option value="<%=agstrEigyoTanto(0,xIdx)%>" selected><%=agstrEigyoTanto(1,xIdx)%></option>
								<% else	%>
									<option value="<%=agstrEigyoTanto(0,xIdx)%>"><%=agstrEigyoTanto(1,xIdx)%></option>
								<% end if %>
								<!-- <% call csMakeList(agstrEigyoTanto,0,1,null,true,agintEigyoTantoCnt) %> -->
							<% next %>
						<% end if %>
					</select>
				</td>
			</tr>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					キーワード
				</td>
				<td nowrap width="*" align="left">
					<input type="text" name="S_Keyword" value="<%=Request("hidKeyword")%>" size="70" maxlength="40" 
								onchange="afSetData2(<%=agSuperUserKbn%>)">&nbsp;&nbsp;
					<% 
					select case Trim(Request("hidKensakuHoho")) 
						case "0"
							xChk1="checked"
							xChk2=""
						case else
							xChk1=""
							xChk2="checked"
					end select
					%>
					<label style="display: inline-block; padding-right: 10px;">
						<input type="radio" name="rdoJoken" value="0" onclick="afSetData5(0,<%=agSuperUserKbn%>)" <%=xChk1%>>
						AND
					</label>
					<label style="display: inline-block; padding-right: 10px;">
						<input type="radio" name="rdoJoken" value="1" onclick="afSetData5(1,<%=agSuperUserKbn%>)" <%=xChk2%>>
						OR
					</label>
				</td>
			</tr>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					&nbsp;
				</td>
				<%
				select case Trim(Request("hidSGkigyo"))
					case "1" 
						xChk1 = "checked"
					case else
						xChk1 = ""
				end select
						
				select case Trim(Request("hidSTorihiki"))
					case "1" 
						xChk2 = "checked"
					case else
						xChk2 = ""
				end select
						
				select case Trim(Request("hidSMeka"))
					case "1" 
						xChk3 = "checked"
					case else
						xChk3 = ""
				end select
						
				select case Trim(Request("hidSTenpo"))
					case "1" 
						xChk4 = "checked"
					case else
						xChk4 = ""
				end select
						
				select case Trim(Request("hidSEigyo"))
					case "1" 
						xChk5 = "checked"
					case else
						xChk5 = ""
				end select
						
				select case Trim(Request("hidSUser"))
					case "1" 
						xChk6 = "checked"
					case else
						xChk6 = ""
				end select
						
				select case Trim(Request("hidSSeikyu"))
					case "1" 
						xChk7 = "checked"
					case else
						xChk7 = ""
				end select
				%>
				<td>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_Gkigyo" value="0" onclick="afSetChkData(1,<%=agSuperUserKbn%>)" <%=xChk1%>>
						外食企業
					</label>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_Torihiki" value="0" onclick="afSetChkData(2,<%=agSuperUserKbn%>)" <%=xChk2%>>
						取引先
					</label>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_Meka" value="0" onclick="afSetChkData(3,<%=agSuperUserKbn%>)" <%=xChk3%>>
						メーカー
					</label>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_Tenpo" value="0" onclick="afSetChkData(4,<%=agSuperUserKbn%>)" <%=xChk4%>>
						店舗
					</label>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_Eigyo" value="0" onclick="afSetChkData(5,<%=agSuperUserKbn%>)" <%=xChk5%>>
						営業所
					</label>
					<label style="display: inline-block; width: auto; padding-right: 5px;">
						<input type="checkbox" name="S_Seikyu" value="0" onclick="afSetChkData(8,<%=agSuperUserKbn%>)" <%=xChk7%>>
						請求のみ利用
					</label>
					<label style="display: inline-block; width: 80px;">
						<input type="checkbox" name="S_User" value="0" onclick="afSetChkData(6,<%=agSuperUserKbn%>)" <%=xChk6%>>
						ユーザ
					</label>
				</td>
			</tr>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					表示対象
				</td>
				<% 
				select case Trim(Request("hidHyojiTaisyo")) 
					case "0"
						xChk1="checked"
						xChk2=""
						xChk3=""
					case "2"
						xChk1=""
						xChk2=""
						xChk3="checked"
					case else
						xChk1=""
						xChk2="checked"
						xChk3=""
				end select
				%>
				<td>
					<label style="display: inline-block; padding-right: 10px;">
						<input type="radio" name="rdoTaisyo" value="0" onclick="afSetData3(0,<%=agSuperUserKbn%>)" <%=xChk1%>>
						全て
					</label>
					<label style="display: inline-block; padding-right: 10px;">
						<input type="radio" name="rdoTaisyo" value="1" onclick="afSetData3(1,<%=agSuperUserKbn%>)" <%=xChk2%>>
						利用可能ユーザ
					</label>
					<label style="display: inline-block; padding-right: 10px;">
						<input type="radio" name="rdoTaisyo" value="2" onclick="afSetData3(2,<%=agSuperUserKbn%>)" <%=xChk3%>>
						利用停止中ユーザ
					</label>
				</td>
			</tr>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					&nbsp;
				</td>
				<%
				select case Trim(Request("hidSSentaku"))
					case "1" 
						xChk1 = "checked"
					case else
						xChk1 = ""
				end select
				%>
				<td nowrap width="*" align="center" valign="middle">
					<table valign="middle">
						<tr nowrap HEIGHT="50">
							<td valign="middle">
								<label style="display: inline-block; padding-right: 20px;">
									<input type="checkbox" name="S_Sentaku" value="0" onclick="afSetChkData(7);" <%=xChk1%>>
									検索結果から、さらに絞り込み検索
								</label>
							</td>
							<td valign="bottom">
								<!--
								 <img src="../Image/button/kensaku.gif" name="search" 
									onclick="if(asFuncIsBlank(document.frmIchiran.S_Keyword)){document.frmIchiran.hidKensakuJoken.value=1;asSetCookie();asGetKensakuInfo(<%=agSuperUserKbn%>);document.frmIchiran.submit()}" 
									alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
								-->
								 <img src="../Image/button/kensaku.gif" name="search" 
									onclick="if(csjKensakuChkSet()==true){document.frmIchiran.submit();}"
									alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
							</td>						
						</tr>
					</table>
				</td>
			</tr>
			<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
			<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
			<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
			<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
			<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
			<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
			<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
			<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		</form>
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
'*  更新履歴　: 2009/04/16 版数を001とする by 土井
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
