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
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_const.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_core.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  機能概要　　　: ログオン履歴検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/08 Rev 9.9.8 新規作成  by 清家
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*                : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<%
'定数宣言
'クリックボタン
Const P_CON_CLICK_BUTTON_SEARCH   = 1 '検索ボタン
Const P_CON_CLICK_BUTTON_DOWNLOAD = 2 'ダウンロードボタン

Dim xSQL				'SQL分
Dim strCnt				'抽出用
Dim strResult()			'SQL実行結果
Dim Userflg				'ユーザ区分(0:ユーザ　1:管理者)
	'メイン処理
	call asMain()

'	'データベース接続解除
'	call cfCloseDatabase


Sub asMain()


	'データベース接続
'	if not cfConnectDatabase then
'		call csOutputLogTxt(err.number, "asMain(kensaku.asp):データベース接続エラー " &  err.Description, "Error","loginh")
'		call asErrorHTML(99)
'		exit sub
'	end if
'   '権限チェック
'	xSQL =			" select	ユーザID	from M_ユーザ"
'	xSQL = xSQL &	" Where		企業CD = "	 & (Session("ComCD"))
'	xSQL = xSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
'	xSQL = xSQL &	" and		利用者区分 = "	& 1
'	Select Case cfMkArraySearchData(xSQL, strCnt, strResult, False)
'		'☆エラー
'		Case SQL_NG			
'			Call csOutputLogTxt(Err.Number, "asMain(kensaku.asp):" & Err.Description & "【SQL】" & xSQL, "Error","loginh")
'			Call cfCloseDatabase
'		    Exit Sub
'		'☆取得成功(管理者)
'		Case SQL_SUCCESS
'			Userflg = 1
'		'☆取得データなし(ユーザ)
'		Case SQL_DATA_NONE
'			Userflg = 0
'	End Select

	Userflg = Request("hidUserflg")

	'検索部のHTML作成
	Call asHTML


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
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'*            : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
Dim xIdx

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
		if (document.frmIchiran.S_Gkigyo.checked == false){
			if (document.frmIchiran.S_Torihiki.checked == false){
				if (document.frmIchiran.S_Meka.checked == false){
					if (document.frmIchiran.S_Tenpo.checked == false){
						if (document.frmIchiran.S_Eigyo.checked == false){
							if (document.frmIchiran.S_User.checked == false){
								if (document.frmIchiran.S_APSer.checked == false){
									alert('キーワード入力時は、キーワード検索対象を選択してください。');
									return false;
								}
							}
						}
					}
				}
			}
		}
	}
return true;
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
}

//絞込みチェック
function afSetData3(intData)
{
	document.frmIchiran.hidKensakuHoho.value=intData;
}

//利用者区分チェック
function afSetDataUserKubun(intData) {
    document.frmIchiran.hidUserKubun.value = intData;
}

//ｽﾃｰﾀｽチェック
function afSetDataStatus(intData) {
    document.frmIchiran.hidStatus.value = intData;
}

//検索ボタンクリック
function afClickButtonSearch() {
    document.frmIchiran.hidMode.value = <%cwStr(P_CON_CLICK_BUTTON_SEARCH)%>;
}

//ダウンロードボタンクリック
function afClickButtonDownload() {
    document.frmIchiran.hidMode.value = <%cwStr(P_CON_CLICK_BUTTON_DOWNLOAD)%>;
}

//チェックボックス用データセット
function afSetChkData(intNo)
{
	//企業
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
	//ユーザID
	if (intNo == 6) {
		if (document.frmIchiran.S_User.checked == true) {
			document.frmIchiran.hidSUser.value = 1
		} else {
			document.frmIchiran.hidSUser.value = 0
		}
	}
	//APServer
	if (intNo == 7) {
		if (document.frmIchiran.S_APSer.checked == true) {
			document.frmIchiran.hidSAPser.value = 1
		} else {
			document.frmIchiran.hidSAPser.value = 0
		}
	}
	
	//さらに絞込み検索
	if (intNo == 8) {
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

//chg sta Rev 11.1.26
//ログオン日妥当性チェック
//function asDatechk(xResult,userflg)
function asDatechk(userflg)
{	
	if (userflg ==1){
	document.frmIchiran.hidKeyword.value = document.frmIchiran.S_Keyword.value
	}
	document.frmIchiran.hidDateF.value = document.frmIchiran.selYearF.value + '/' + document.frmIchiran.selMonthF.value + '/' + document.frmIchiran.selDayF.value; 
	document.frmIchiran.hidDateT.value = document.frmIchiran.selYearT.value + '/' + document.frmIchiran.selMonthT.value + '/' + document.frmIchiran.selDayT.value; 
	var motoDateF = new Date(document.frmIchiran.selYearF.value,document.frmIchiran.selMonthF.value,document.frmIchiran.selDayF.value,"0","0")
	var motoDateT = new Date(document.frmIchiran.selYearT.value,document.frmIchiran.selMonthT.value,document.frmIchiran.selDayT.value,"0","0")
	//1ヵ月後の月を取り出す
	var diff = Number(document.frmIchiran.selMonthF.value) + 1;
	//1ヵ月後の日付を取り出す
	var motoDateNextm = new Date(document.frmIchiran.selYearF.value,diff,document.frmIchiran.selDayF.value,"0","0")
	

		if(document.frmIchiran.selYearF.value==0){
			if(document.frmIchiran.hidDateF.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
		if(document.frmIchiran.selMonthF.value==0){
			if(document.frmIchiran.hidDateF.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
		if(document.frmIchiran.selDayF.value==0){
			if(document.frmIchiran.hidDateF.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
		if(document.frmIchiran.selYearT.value==0){
			if(document.frmIchiran.hidDateT.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
		if(document.frmIchiran.selMonthT.value==0){
			if(document.frmIchiran.hidDateT.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
		if(document.frmIchiran.selDayT.value==0){
			if(document.frmIchiran.hidDateT.value!='0/0/0'){
					alert('日付の設定が不正です。');
//					xResult=false
//					return xResult;
					return false;
			}
		}
	//From>Toはエラー
	if(document.frmIchiran.hidDateT.value!='0/0/0'){
		if (motoDateF.getTime() > motoDateT.getTime()){
			alert('日付の設定が不正です。');
//			xResult=false
//			return xResult;
			return false;
		}
	}
	//1ヶ月以上はエラー
	//else if (motoDateT.getTime() > motoDateNextm.getTime()){
	//	alert('日付は1ヶ月以内で選択してください。');
	//	xResult=false
	//	return xResult;
	//}
//	xResult=true
//	return xResult
	return true;
}
//chg end Rev 11.1.26

//検索ﾎﾞﾀﾝ押下時ﾁｪｯｸ＆ｾｯﾄ処理
function csjChkSet(vUserFlg){

	if (vUserFlg == 1){
		if(asFuncIsBlank(document.frmIchiran.S_Keyword) == false){return false}
	}
	if(asDatechk(vUserFlg) == false){return false;}

	document.frmIchiran.hidKensakuJoken.value=1;
	asSetCookie();
	return true;
}
//-->
</script>
<%if Userflg = 1 then%>
<body style="margin:0px;" onload="asGetCookie()">
<%else%>
<body style="margin:0px;" >
<%end if%>
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr>
		<td>
			<img Src="../Image/header/ログオン履歴.gif" WIDTH="776" HEIGHT="55">
		</td>
	</tr>
	<tr>
		<td>
			<table width="750" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmDefault" target="_parent">
						<td align="left">&nbsp;&nbsp;
							<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85" id=image1 name=image1>
						</td>
					</form>
				</tr>
			</table>
		</td>
	</tr>
</table>
<table border="0" cellspacing="0" cellpadding="0" width="776">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return csjChkSet(<%=Userflg%>);">
<%if Userflg = 1 then%>
		<tr height="25px">
			<td width="20%" align="center" valign="middle">表示件数</td>
			<td >
				<select name="selHyozikensu" style="width:50px;" onchange="afSetData1();">
					<option name="Ken10" value="10">10</option>
					<option name="Ken20" value="20">20</option>
					<option name="Ken50" value="50">50</option>
					<option name="Ken100" value="100">100</option>
					<option name="Ken150" value="150">150</option>
					<option name="Ken200" value="200">200</option>
				</select>件
			</td>
		</tr>
		<tr height="25px">
			<td width="20%" align="center" valign="middle">キーワード</td>
			<td>
				<input type="text" name="S_Keyword" size="46" maxlength="40" onchange="afSetData2">
				<input type="radio" name="rdoJoken" value="0" onclick="afSetData3(0)" id="rdoJoken_0"><label for="rdoJoken_0">AND</label>
				<input type="radio" name="rdoJoken" value="1" onclick="afSetData3(1)" id="rdoJoken_1" checked><label for="rdoJoken_1">OR</label>
			</td>
		</tr>
		<tr height="25px">
			<td width="20%">&nbsp;</td>
				<td  ><input type="checkbox" name="S_Gkigyo" value="0" onclick="afSetChkData(1)" id="S_Gkigyo"><label for="S_Gkigyo">企業</label>
				<input type="checkbox" name="S_Torihiki" value="0" onclick="afSetChkData(2)" id="S_Torihiki"><label for="S_Torihiki">取引先</label>
				<input type="checkbox" name="S_Meka" value="0" onclick="afSetChkData(3)" id="S_Meka"><label for="S_Meka">ﾒｰｶｰ</label>
				<input type="checkbox" name="S_Tenpo" value="0" onclick="afSetChkData(4)" id="S_Tenpo"><label for="S_Tenpo">店舗</label>
				<input type="checkbox" name="S_Eigyo" value="0" onclick="afSetChkData(5)" id="S_Eigyo"><label for="S_Eigyo">営業所</label>
				<input type="checkbox" name="S_User" value="0" onclick="afSetChkData(6)" id="S_User"><label for="S_User">ﾕｰｻﾞID</label>
				<input type="checkbox" name="S_APSer" value="0" onclick="afSetChkData(7)" id="S_APSer"><label for="S_APSer">APｻｰﾊﾞｰ</label>
			</td>							
		</tr>
<%end if%>
		<tr height="25px">
			<td width="20%" align="center" valign="middle">ログオン日時</td>
			<td >
				<select name="selYearF">
					<option value="0" ></option>
					<%For xIdx = (CInt(Left(Format(Now(),"yyyymmdd"),4)) - 1) To (CInt(Left(Format(Now(),"yyyymmdd"),4)) + 1)%>
					<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION>
					<%Next%>
				</select>&nbsp;<font valign="middle">年</font>

				<select name="selMonthF">
					<option value="0" ></option>
					<%
					xidx=1
					Do until xidx=13%>
						<%if len(xidx)=1 then%>
							<option value=<%= "0" & xidx%> ><%=xidx%></option>
						<%else%>
							<option value=<%=xidx%> ><%=xidx%></option>
						<%
						end if
						xidx=xidx+1
					Loop%>
				</select>&nbsp;<font valign="middle">月</font>

				<select name="selDayF">
					<option value="0" ></option>
					<%
					xidx=1
					Do until xidx=32%>
						<%if len(xidx)=1 then%>
							<option value=<%= "0" & xidx%> ><%=xidx%></option>
						<%else%>
							<option value=<%=xidx%> ><%=xidx%></option>
						<%
						end if
						xidx=xidx+1
					Loop%>
				</select>&nbsp;<font valign="middle">日</font>
			～

				<select name="selYearT">
					<option value="0" ></option>
					<%For xIdx = (CInt(Left(Format(Now(),"yyyymmdd"),4)) - 1) To (CInt(Left(Format(Now(),"yyyymmdd"),4)) + 1)%>
					<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION>
					<%Next%>
				</select>&nbsp;<font valign="middle">年</font>

				<select name="selMonthT">
					<option value="0" ></option>
					<%
					xidx=1
					Do until xidx=13%>
						<%if len(xidx)=1 then%>
							<option value=<%= "0" & xidx%> ><%=xidx%></option>
						<%else%>
							<option value=<%=xidx%> ><%=xidx%></option>
						<%
						end if
						xidx=xidx+1
					Loop%>
				</select>&nbsp;<font valign="middle">月</font>

				<select name="selDayT">
					<option value="0" ></option>
					<%
					xidx=1
					Do until xidx=32%>
						<%if len(xidx)=1 then%>
							<option value=<%= "0" & xidx%> ><%=xidx%></option>
						<%else%>
							<option value=<%=xidx%> ><%=xidx%></option>
						<%
						end if
						xidx=xidx+1
					Loop%>
				</select>&nbsp;<font valign="middle">日</font>
			</td>
		</tr>
        
<%If Userflg = 1 Then%>
		<tr height="25px">
			<td width="20%" align="center" valign="middle">利用者区分</td>
			<td>
				<input type="radio" name="rdoUserKubun" value="0" onclick="afSetDataUserKubun(0)" id="rdoUserKubun_0"><label for="rdoUserKubun_0">管理者ログオンのみ</label>
				<input type="radio" name="rdoUserKubun" value="1" onclick="afSetDataUserKubun(1)" id="rdoUserKubun_1" checked><label for="rdoUserKubun_1">全て</label>
			</td>
		</tr>
        
		<tr height="25px">
			<td width="20%" align="center" valign="middle">ステータス</td>
			<td>
				<input type="radio" name="rdoStatus" value="0" onclick="afSetDataStatus(0)" id="rdoStatus_0" checked><label for="rdoStatus_0">ログオン成功のみ</label>
				<input type="radio" name="rdoStatus" value="1" onclick="afSetDataStatus(1)" id="rdoStatus_1"><label for="rdoStatus_1">ログオン失敗のみ</label>
				<input type="radio" name="rdoStatus" value="2" onclick="afSetDataStatus(2)" id="rdoStatus_2"><label for="rdoStatus_2">全て</label>
			</td>
		</tr>
<%End If%>

		<tr height="25px" >
			<td width="20%">&nbsp;</td>
			<%if Userflg=1 then%>
				 <td align="center" valign="middle">
					 <table>
						<tr>
							<td>
								<input type="checkbox" name="S_Sentaku" value="0" onclick="afSetChkData(8);" id="S_Sentaku">
								<label for="S_Sentaku">検索結果から、さらに絞り込み検索&nbsp;&nbsp;</label>
							</td>
							<td valign="bottom">
							<!--
								 <img src="../Image/button/kensaku.gif" name="search" 
									onclick="if(asFuncIsBlank(S_Keyword)){var res;if(asDatechk(res,1) == true){hidKensakuJoken.value=1;asSetCookie();document.frmIchiran.submit()}}" 
									alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
							-->
								 <img src="../Image/button/kensaku.gif" name="search" 
									onclick="afClickButtonSearch();if(csjChkSet(1)==true){document.frmIchiran.submit();}"
									alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
                                <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
								     <img src="../Image/button/download.gif" name="download" 
									    onclick="afClickButtonDownload();if(csjChkSet(1)==true){document.frmIchiran.submit();}"
									    alt="ダウンロード" value="ダウンロード" style="cursor:hand">
                                <%End If %>
							</td>
						</tr>
					</table>
				</td>
			<%else%>
		</tr>
		<tr height="25px">
		<td width="20%">&nbsp;</td>
				<td align="center" valign="bottom">
				<!--
					<img src="../Image/button/kensaku.gif" name="search" 
						onclick="var res;if(asDatechk(res,0) == true){hidKensakuJoken.value=1;asSetCookie();document.frmIchiran.submit()}" 
						alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
				-->
					<img src="../Image/button/kensaku.gif" name="search" 
						onclick="if(csjChkSet(0)==true){document.frmIchiran.submit();}"
						alt="検索" value="検索" WIDTH="85" HEIGHT="27" style="cursor:hand">
				</td>
			<%end if%>
		</tr>
		<!--渡し用-->
		<input type="hidden" name="hidKeyword">
		<input type="hidden" name="hidHyozikensu">
		<input type="hidden" name="hidKensakuHoho" value="1">
		<input type="hidden" name="hidSGkigyo">
		<input type="hidden" name="hidSTorihiki">
		<input type="hidden" name="hidSMeka">
		<input type="hidden" name="hidSTenpo">
		<input type="hidden" name="hidSEigyo">
		<input type="hidden" name="hidSUser">
		<input type="hidden" name="hidSAPser">
		<input type="hidden" name="hidSSentaku">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidMode">
		<input type="hidden" name="hidUserKubun" value="1">
		<input type="hidden" name="hidStatus" value="0">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidDateF">
		<input type="hidden" name="hidDateT">
		<input type="hidden" name="hidUserflg" value="<%=Userflg%>">
		<!---->
	</form>
</table>
</body>
</html>
<%
End Sub
%>
