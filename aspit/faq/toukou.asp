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
'*  ファイル名　  : Toukou.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　  : 2009/09/11 Rev 9.9.11 新規作成  by 清家
'*  更新履歴　    : 2011/01/13 Rev 11.1.13 メール送信対応 by M.Iiduka
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ヘルプ詳細</title>
</head>
<script Language="JavaScript">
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
}

function ajCheck(pFlg)
{
var jIdx;
	if (frmMeisai.hidCnt.value<2){
		if (pFlg==1){
			frmMeisai.chkGyom.checked=true;}
		else{
			frmMeisai.chkGyom.checked=false;}}
	else{
		for (jIdx=0;jIdx<frmMeisai.chkGyom.length;jIdx++){
			if (pFlg==1){
				frmMeisai.chkGyom[jIdx].checked=true;}
			else{
				frmMeisai.chkGyom[jIdx].checked=false;}
		}
	}
}
function ajSearchCheck(flg)
{
var jIdx;
var LoopNumber;
var xCode;
var xbyte = 0;
	if (frmMeisai.hidPhase.value==6){
			if (frmMeisai.txtAnswer.value==''){
				alert('回答を入力してください');
				return false;}
	}else{
		if(flg !=1){
			if (frmMeisai.txtDai.value==''){
				alert('件名を入力してください');
				return false;}
			if (frmMeisai.txtQuestion.value==''){
				alert('内容を入力してください');
				return false;}
			//件名のbyteを数える	
			for (LoopNumber = 0; LoopNumber < frmMeisai.txtDai.value.length; LoopNumber++) {
			    xCode = frmMeisai.txtDai.value.charCodeAt(LoopNumber);
			    if ( (xCode >= 0x0 && xCode < 0x81) || (xCode == 0xf8f0) || (xCode >= 0xff61 && xCode < 0xffa0) || (xCode >= 0xf8f1 && xCode < 0xf8f4)) {
			        xbyte += 1;
			    } else {
			        xbyte += 2;
			    }
			}
			
			if(xbyte >= 100){
				alert('問合せ件名の入力が多すぎます');
				return false;
			}
			xbyte = 0;
			//内容のbyteを数える	
			for ( LoopNumber = 0; LoopNumber < frmMeisai.txtQuestion.value.length; LoopNumber++) {
			    xCode = frmMeisai.txtQuestion.value.charCodeAt(LoopNumber);
			    if ( (xCode >= 0x0 && xCode < 0x81) || (xCode == 0xf8f0) || (xCode >= 0xff61 && xCode < 0xffa0) || (xCode >= 0xf8f1 && xCode < 0xf8f4)) {
			        xbyte += 1;
			    } else {
			        xbyte += 2;
			    }
			}
			if(xbyte >= 2000){
				alert('内容の入力が多すぎます');
				return false;
			}
		}
	}
	if (frmMeisai.hidCnt.value<2){
		if (frmMeisai.chkGyom.checked==true){
			return true;}}
	else{
		for (jIdx=0;jIdx<frmMeisai.chkGyom.length;jIdx++){
			if (frmMeisai.chkGyom[jIdx].checked==true){
				return true;}
		}
	}
	alert("関連業務を選択してください");
	return false;
}
function ajSearchCheckKaito(flg)
{
var jIdx;
var LoopNumber;
var xCode;
var xbyte = 0;
	if (frmMeisai.hidPhase.value==7){
			if (frmMeisai.txtAnswer.value==''){
				alert('回答を入力してください');
				return false;}
	}
	xbyte = 0;
	//回答のbyteを数える	
	for ( LoopNumber = 0; LoopNumber < frmMeisai.txtAnswer.value.length; LoopNumber++) {
	    xCode = frmMeisai.txtAnswer.value.charCodeAt(LoopNumber);
	    if ( (xCode >= 0x0 && xCode < 0x81) || (xCode == 0xf8f0) || (xCode >= 0xff61 && xCode < 0xffa0) || (xCode >= 0xf8f1 && xCode < 0xf8f4)) {
	        xbyte += 1;
	    } else {
	        xbyte += 2;
	    }
	}
	if(xbyte >= 2000){
		alert('回答の入力が多すぎます');
		return false;
	}
	if (frmMeisai.hidCnt.value<2){
		if (frmMeisai.chkGyom.checked==true){
			return true;}}
	else{
		for (jIdx=0;jIdx<frmMeisai.chkGyom.length;jIdx++){
			if (frmMeisai.chkGyom[jIdx].checked==true){
				return true;}
		}
	}
	alert("関連業務を選択してください");
	return false;
}
//内容確認
function afKakunin()
{
	if(ifra_File.frmUpLoad.hidUploadFileCnt.value==0){
		ifra_File.frmUpLoad.submit();
	}else{frmMeisai.submit();
	}
}

//submit
function afFileload()
{	
	frmMeisai.submit();
}

//-->
</script>

<%
'ﾌｨｰﾙﾄﾞ用変数

Dim apPhase		'ﾌｪｰｽﾞ
Dim apGyomTbl()	'業務テーブル
Dim apCnt		'業務件数
Dim apQATbl()	'検索結果

Dim xarrTempData()	'データチェック用テーブル
Dim xintTempCnt		'データチェック用カウンタ

Dim agstrSessionID	'初期セッション用変数
Dim agStrCreateDate	'初期更新日付用変数

Const PHA_FIRSTScreen=0	'新規投稿画面
Const PHA_INSERTProcessing=1	'新規投稿処理
Const PHA_DEFAULTScreen=2	'検索結果画面
Const PHA_UPDATEScreen_TOUKOU=3	'投稿修正画面
Const PHA_UPDATEProcessing_TOUKOU=4	'投稿修正処理
Const PHA_DELETEProcessing_TOUKOU=5	'投稿削除処理
Const PHA_UPDATEScreen_KAITOU=6	'回答修正画面
Const PHA_UPDATEProcessing_KAITOU=7	'回答修正処理
Const PHA_DELETEProcessing_KAITOU=8	'回答消去処理
'Rev9.9.11
Const PHA_FILE_INSERT=9	'ファイルアップデート処理


	if cstr(Request("hidSessionID"))="" then
		'セッションID
		agstrSessionID = session.SessionID
		'システム日付
		agStrCreateDate = cfSetDatetime()
	else
		'セッションID
		agstrSessionID = cstr(Request("hidSessionID"))
		'システム日付
		agStrCreateDate = cstr(Request("hidCreateDate"))
	end if
	'メイン
	if cfConnectDatabase = false then	'DB接続
		call csOutputLogTxt(err.number, "Toukou.asp:データベース接続エラー " &  err.Description, "Error","FAQ")
		call asDisplayMsg(99)
	else
		'メイン処理
		call asMain
		call cfCloseDatabase	'DB接続解除
	end if
	
sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	'フェイズ設定
	apPhase = cstr(Request("hidPhase"))

	select Case cint(apPhase)
	Case PHA_FIRSTScreen
	'新規登録
		if not(asGetGyom()) then exit sub
		call asDisplayHTML(apPhase)
	case PHA_DEFAULTScreen,PHA_UPDATEScreen_TOUKOU,PHA_UPDATEScreen_KAITOU
	
		if not(asGetGyom()) then exit sub
		if not(asGetData()) then exit sub
		call asDisplayHTML(apPhase)
	case PHA_INSERTProcessing
	'問合せ
		if not(asGetGyom()) then exit sub
		if not(afInsData()) then exit sub
	case PHA_UPDATEProcessing_TOUKOU
	'問合せ修正
		if not(asGetGyom()) then exit sub
		if not(afUpdData()) then exit sub
		call asGotoDisplay
	case PHA_DELETEProcessing_TOUKOU
	'問合せ削除
		if not(afDelData()) then exit sub
	case PHA_UPDATEProcessing_KAITOU
	'回答／回答修正(PHA_FILE_INSERTとセット)
		if not(asGetGyom()) then exit sub
		if not(afInsKaito()) then exit sub		
	case PHA_DELETEProcessing_KAITOU
	'回答削除
		if not(asGetGyom()) then exit sub
		if not(afDelKaito()) then exit sub
		call asGotoDisplay
	case PHA_FILE_INSERT
	'ファイル挿入
		if not(afInsFile()) then exit sub
		'Displayに飛ばす
		call asGotoDisplay
	end select
	
End sub
%>

<%
Sub asDisplayHTML(pPhase)
'************************************************************************
'*  関数名　　: asDisplayHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'*  更新履歴　: 2011/01/13 Rev 11.1.13 メール送信対応 by M.Iiduka
'************************************************************************
Dim xRow		'ｶｳﾝﾀ
Dim xCol		'ｶｳﾝﾀ
Dim xChecked	'チェックボックス用変数
Dim xBgcolor	'バックグラウンドカラー
Dim xForecolor	'フォントカラー
Dim xMailSend   'メール送信有無
%>
<body style="margin:0px;" >
	<form action="../FAQ/Toukou.asp" method="post" name="frmMeisai" target="_self">
		<table cellspacing="0" cellpadding="0" border="0" WIDTH="750">
		<%'■ヘッダー部■%>
			<tr>
				<td>
					<img Src="../Image/header/FAQ(投稿).gif" WIDTH="776" HEIGHT="55">
				</td>
			</tr>
			<tr>
				<td>
					<table border="0" cellspacing="0" cellpadding="0" WIDTH="776">
						<tr>
							<td width="15%" align="center">
								<img src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85" style="cursor:hand" onclick="if (window.confirm('トップ画面に戻りますか？')) {frmTop.submit();}">
							</td>
							<td width="55%">
								&nbsp;
							</td>
							<td width="15%" align="right">
								<%select case cint(pPhase)%>
									<%Case PHA_FIRSTScreen			'新規%>
										<img src="../Image/button/kakiko.gif" alt="書き込む" WIDTH="85" name="btnUpd" value="更新" style="cursor:hand" onclick="asFuncIsBlank(txtDai),asFuncIsBlank(txtQuestion),frmMeisai.hidPhase.value=<%=PHA_INSERTProcessing%>;if(ajSearchCheck(<%=0%>)){if (window.confirm('登録を行ないますか？')) {frmMeisai.submit();}}">
									<%Case PHA_UPDATEScreen_TOUKOU	'内容%>
										<img src="../Image/button/kakiko.gif" alt="書き込む" WIDTH="85" name="btnUpd" value="更新" style="cursor:hand" onclick="asFuncIsBlank(txtDai),asFuncIsBlank(txtQuestion),frmMeisai.hidPhase.value=<%=PHA_UPDATEProcessing_TOUKOU%>;if(ajSearchCheck(<%=0%>)){if (window.confirm('内容を修正しますか？')) {frmMeisai.submit();}}">
									<%Case PHA_UPDATEScreen_KAITOU	'回答%>
										<img src="../Image/button/kakiko.gif" alt="書き込む" WIDTH="85" name="btnUpd" value="更新" style="cursor:hand" onclick="asFuncIsBlank(txtAnswer),frmMeisai.hidPhase.value=<%=PHA_UPDATEProcessing_KAITOU%>;if(ajSearchCheckKaito(<%=0%>)){if (window.confirm('回答を修正しますか？')) {afKakunin();}}">
								<%end select%>
							</td>
							<td width="15%" align="right">
								<img src="../Image/button/modoru.gif" alt="戻る" WIDTH="85" style="cursor:hand" onclick="frmModoru.submit();">
							</td>
						</tr>
					</table>
				</td>
			</tr>
		</table>
		<%'■業務■%>
		<table border="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/関連業務.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="27px">
								&nbsp;
							</td>
							<td width="500">
								<table border="0" WIDTH="100%">
							<%	for xRow=0 to int((apCnt-1)/5)%>
									<tr height="22px">
							<%		for xCol=0 to 4	
										if xRow*5+xCol < apCnt then	
											if isNull(apGyomTbl(2,xRow*5+xCol)) then
												xChecked=""
												xForecolor="black"
												xBgcolor="#ffffec"
											else
												xChecked="checked"
												xForecolor="black"
												xBgcolor="Aqua"
											end if
							%>
										<td width="20%">
											<input type="checkbox" value="<%=apGyomTbl(0,xRow*5+xCol)%>" name="chkGyom" <%=xChecked%>><%=apGyomTbl(1,xRow*5+xCol)%>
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
						<input type="hidden" name="hidCnt" value="<%=apCnt%>">
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■よくある質問■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" WIDTH="776" border="0">
						<tr height="27px">
							<td WIDTH="133px" align="right" valign="bottom">
								<img src="../Image/midashi/YokuSitu.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="27px">
								&nbsp;
							</td>
						<%if cint(pPhase)=PHA_FIRSTScreen then%>
							<td colspan="2" valign="top">
								<input type="checkbox" value="1" name="chkYokuaru">掲載
							</td>
						<%else%>
							<%if cstr(apQATbl(7,0))=1 then%>
							<td colspan="2" valign="top">
								<input type="checkbox" value="1" name="chkYokuaru" Checked>掲載
							</td>
							<%else%>
							<td colspan="2" valign="top">
								<input type="checkbox" value="1" name="chkYokuaru">掲載
							</td>
							<%end if%>
						<%end if%>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
		<%'■表示選択■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="27px">
							<td WIDTH="133px" align="right" valign="bottom">
								<img src="../Image/midashi/表示.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="200px" align="left" valign="top">
				<%		if cint(pPhase)=PHA_FIRSTScreen then	%>
								<input type="radio" value="0" name="rdoDisp" checked>管理者のみ
								<input type="radio" value="1" name="rdoDisp">一般
							</td>
						</tr>
				<%		else
							if cstr(apQATbl(4,0))="0" then
				%>				<input type="radio" value="0" name="rdoDisp" checked>管理者のみ
								<input type="radio" value="1" name="rdoDisp">一般
							</td>
						</tr>
				<%			else%>
								<input type="radio" value="0" name="rdoDisp">管理者のみ
								<input type="radio" value="1" name="rdoDisp" checked>一般
							</td>
						</tr>
				<%			end if
						end if%>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
		<%	select case cint(pPhase)
			case PHA_FIRSTScreen%>
			<%'■問合せ件名■%>
			<tr align="right">
				<td>&nbsp;</td>
			</tr>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/問合せ件名.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="444px" align="left">
								<textarea name="txtDai" maxlength="100" style="ime-mode:active;width:100%" rows="3"></textarea>
							</td>
							<td>
								<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<%'■問合せ内容■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/naiyou.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="444px" align="left">
								<textarea name="txtQuestion" maxlength="2000" style="ime-mode:active;width:100%" rows="10"></textarea>
							</td>
							<td>
								<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<%'■メール送信■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/mailSend.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="444px" align="left">
								<input type="checkbox" value="1" name="chkMailSend" 
								onclick="if(this.checked==true){this.value=1;}else{this.value=0;}"
								checked>対象管理者へ問合せ内容をメール送信
							</td>
							<td>&nbsp;</td>
						</tr>
		<%	case else%>
			<%'■問合せ件名■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/問合せ件名.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<input type="hidden" name="hidDai" value="<%=replace(apQATbl(1,0),"<br>",chr(10))%>">
				<%	if cint(pPhase)= PHA_UPDATEScreen_TOUKOU then%>
							<td width="444px" align="left">
								<textarea name="txtDai" maxlength="100" style="ime-mode:active;width:100%" rows="2"><%=replace(apQATbl(1,0),"<br>",chr(10))%></textarea>
							</td>
							<td>
								<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
							</td>
						</tr>
				<% elseif cint(pPhase)= PHA_UPDATEScreen_KAITOU then%>
							<td width="360px" align="left">
								<%=apQATbl(1,0)%>
							</td>
						</tr>
				<% end if%>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■問合せ内容■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/naiyou.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<input type="hidden" name="hidQuestion" value="<%=replace(apQATbl(2,0),"<br>",chr(10))%>">
				<%	if cint(pPhase)= PHA_UPDATEScreen_TOUKOU then%>		
							<td width="444px" align="left">
								<textarea name="txtQuestion" style="ime-mode:active;width:100%" rows="10"><%=replace(apQATbl(2,0),"<br>",chr(10))%></textarea>
							</td>
							<td>
								<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
							</td>
						</tr>
				<% elseif cint(pPhase)= PHA_UPDATEScreen_KAITOU then%>
							<td width="360px" align="left">
								<%=apQATbl(2,0)%>
							</td>
						</tr>
				<% end if%>
			<% if cint(pPhase)= PHA_UPDATEScreen_TOUKOU then %>
					</table>
				</td>
			</tr>
			<%'■メール送信■%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/mailSend.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="444px" align="left">
								<input type="checkbox" value="0" name="chkMailSend"
								onclick="if(this.checked==true){this.value=1;}else{this.value=0;}">対象管理者へ変更内容をメール送信
							</td>
							<td>&nbsp;</td>
						</tr>
			<% end if %>
		<%	end select	%>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
	<%'■回答■%>
	<%	select case cint(pPhase)
		case PHA_FIRSTScreen%>
	<%	case else
			if not(isNull(apQATbl(6,0))) then 
				apQATbl(6,0)="最終更新：" & apQATbl(6,0)
			end if
	%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/kaitou-naiyou.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<%	if cint(pPhase)= PHA_UPDATEScreen_TOUKOU then
									if isNull(apQATbl(3,0)) then%>
										<%="&nbsp;"%>
									<%else%>
							<td width="360px" align="left">
										<%=apQATbl(3,0)%>
									<%end if%>
							</td>
						</tr>
							<% elseif cint(pPhase)= PHA_UPDATEScreen_KAITOU then%>
								<%	if isNull(apQATbl(3,0)) then
										apQATbl(3,0)=""
									end if%>
							<td width="444px" align="left">
								<textarea name="txtAnswer" maxlength="2000" style="ime-mode:active;width:100%" rows="10"><%=replace(apQATbl(3,0),"<br>",chr(10))%></textarea>
							</td>
							<td>
								<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
							</td>
						</tr>
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
											<img src="../Image/midashi/mailSend.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<%
							xChecked = ""
							xMailSend = 0
							if CStr(apQATbl(3,0))="" then
								xChecked = "checked"
								xMailSend = 1
							end if
							%>
							<td width="444px" align="left">
								<input type="checkbox" value="<%=xMailSend%>" name="chkMailSend" 
								onclick="if(this.checked==true){this.value=1;}else{this.value=0;}" 
								<%=xChecked%>>対象管理者へ変更内容をメール送信
							</td>
							<td>&nbsp;</td>
						</tr>
							<% end if%>
					</table>
				</td>
			</tr>
			<tr valign="bottom">
				<td>
	<%	end select	%>
					<input type="hidden" name="hidPhase" value="<%=apPhase%>">
					<input type="hidden" name="hidID" value="<%=Request("hidID")%>">
					<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
					<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■添付ファイル■%>
			<%select case cint(pPhase)%>
				<%case PHA_UPDATEScreen_KAITOU%>
			<tr height="30px">
				<td>
					<iframe src="file.asp?hidSessionId='<%=agStrSessionId%>'&hidID=<%=apQATbl(0,0)%>&hidCreateDate='<%=agStrCreateDate%>'" name="ifra_File" scrolling="no" frameborder="0" width="750px" height="22px" 　marginheight="0" marginwidth="0" framespacing="0">
					</iframe>
				</td>
			</tr>
				<%case PHA_FIRSTScreen%>
				<%case PHA_UPDATEScreen_TOUKOU%>
			<tr>
				<td>
					<table CELLSPACING="1" CELLPADDING="1" border="0">
				<%if (apQATbl(8,0)) <> "Null" then%>
						<td WIDTH="133px" align="right">
							<img src="../Image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17">
						</td>
						<td width="28px">
							&nbsp;
						</td>
						<td>
							<%=(apQATbl(8,0))%>
						</td>
				<%end if%>
					</table>
				</td>
			<%end select%>
		</table>
		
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
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
	</form>
	<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
	</form>
	<form action="kensaku_Top.asp" method="post" name="frmModoru" target="_parent">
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
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
	</form>
</body>
</html>
<% 
End sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "1"
	case 5
		xMsg = "3"
	case 98
		xMsg = "98"
	case 99
		xMsg = "99"
	end select	
	
	%>
	
	<body onload="frmModoru.submit()">
		<form action="Kekka.asp" name="frmModoru">
			<table border="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<input type="hidden"value="<%=xMsg%>" name="resultCd"></td></tr>
			</table>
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
			<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
			<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
			<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
		</form>
	</body>
	
	</html>
	<% 

End sub
%>

<%
function asGetGyom()
'************************************************************************
'*  関数名　　: asGetGyom() 
'*  版数　　　: 001
'*  機能概要　: 使用業務一覧取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql
Dim xID

	if Request("hidID")="" then
		xID=0
	else
		xID=Request("hidID")
	end if
	xSql = " SELECT KN_業務一覧.業務CD,KN_業務一覧.業務名称,WK_業務.業務CD FROM KN_業務一覧"
	if cstr(Session("ComType"))<>CON_ASPIT then
	'修正後
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSql = xSql & " LEFT JOIN (SELECT * FROM KN_問合業務ﾘﾝｸ WHERE 問合ID=" & xID & ") WK_業務"
	xSql = xSql & " ON KN_業務一覧.業務CD=WK_業務.業務CD"
	xSql = xSql & " ORDER BY KN_業務一覧.業務CD"

	select case cfMkArraySearchData(xSql,apCnt,apGyomTbl,false)
	case SQL_SUCCESS
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	case else
	'エラー
	end select
	
	asGetGyom = true

end function
%>

<%
function asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 問合せ内容取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql
Dim xTemp
	asGetData = false
	
	xSql = " SELECT KN_問合せ.問合ID,KN_問合せ.件名,KN_問合せ.内容 "
	xSql = xSql & ",KN_回答.回答内容,KN_問合せ.ﾕｰｻﾞ表示区分 "
	xSql = xSql & ",KN_問合せ.更新日付,KN_回答.更新日付,KN_問合せ.よくある質問フラグ "
	xSql = xSql & ",KN_回答.ファイル名,KN_回答.添付ファイル "
	xSql = xSql & " FROM KN_問合せ"
	xSql = xSql & " LEFT JOIN KN_回答"
	xSql = xSql & "   ON KN_問合せ.問合ID=KN_回答.問合ID"
	xSql = xSql & " WHERE KN_問合せ.問合ID=" & Request("hidID")
	select case cfMkArraySearchData(xSql,xTemp,apQATbl,false)
	case SQL_SUCCESS
	
	Case SQL_DATA_NONE
		call asDisplayMsg(98)
		Exit Function
		
	case else
	'エラー
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	end select

	asGetData = true

end function
%>

<%
function afInsKaito()
'************************************************************************
'*  関数名　　: afInsKaito() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************

Dim xSql
Dim xGyom
Dim xIdx
Dim xSysDate
Dim xTmpAry()
Dim xTemp

	afInsKaito = false
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 問合ID "
	xSql = xSql & " FROM KN_問合せ"
	xSql = xSql & " WHERE 問合ID = " & Request("hidID")
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, false)
		Case SQL_NG
			'エラー
			call asDisplayMsg(99)
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Exit Function
		Case SQL_DATA_NONE
			call asDisplayMsg(98)
			Exit Function
	End Select
	'データ有ならトランザクション開始
	objConn.BeginTrans
	
	xGyom = split(request("chkGyom"),",")
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	xSql = " DELETE FROM KN_問合業務ﾘﾝｸ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	end if
	
	for xIdx=0 to ubound(xGyom)
		xSql = " INSERT INTO KN_問合業務ﾘﾝｸ (問合ID,業務CD,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " VALUES ("
		xSql = xSql & " " & Request("hidID")
		xSql = xSql & "," & xGyom(xIdx)
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & xSysDate & "')"

		objConn.execute xSql
	
		if err<>0 then
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end if
	next
	
	xSql = " DELETE FROM KN_回答"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = " INSERT INTO KN_回答 (問合ID,回答内容,"
	xSql = xSql & " ﾕｰｻﾞID,更新日付)"
	xSql = xSql & " VALUES ("
	xSql = xSql & " " & Request("hidID")
	xSql = xSql & ",'" & replace(Request("txtAnswer"),chr(10),"<br>") & "'"
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & xSysDate & "')"

	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if
	
	xSql = " UPDATE KN_問合せ SET"
	if Request("chkYokuaru")=1 then
		xSql = xSql & " よくある質問フラグ=1 "
		xSql = xSql & ",ﾕｰｻﾞ表示区分=" & Request("rdoDisp")
	else
		xSql = xSql & " よくある質問フラグ=0 "
		xSql = xSql & ",ﾕｰｻﾞ表示区分=" & Request("rdoDisp")
	end if
	xSql = xSql & " WHERE 問合ID=" & Request("hidID")
	objConn.execute xSql
	
	objConn.CommitTrans
	
	'ﾒｰﾙ送信
	if CStr(Request("chkMailSend")) = "1" then
		if not afSendMail(2) Then Exit Function
	end if
	
	afInsKaito = true%>
	<html>
		<body onload="afFileload()">
			<form action="../FAQ/Toukou.asp?hidPhase=<%=PHA_FILE_INSERT%>" method="post" name="frmMeisai" target="_self">
				<input type="hidden" name="hidID" value="<%=Request("hidID")%>">
				<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
				<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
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
				<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
				<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
				<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
			<form>
		</body>
	</html>
<%					
end function
%>

<%
function afDelKaito()
'************************************************************************
'*  関数名　　: afDelKaito() 
'*  版数　　　: 001
'*  機能概要　: 回答削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql

	afDelKaito = false

	xSql = " DELETE FROM KN_回答"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	end if
	xSql = " DELETE FROM WM_ファイルアップロード "

	xSql = xSql & "WHERE SESSIONID = " & agStrSessionId & " AND 作成日時 = '" & agstrCreateDate & "'"
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	end if

	afDelKaito = true

end function
%>

<%
function afInsData()
'************************************************************************
'*  関数名　　: afInsData() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql
Dim xGyom
Dim xIdx
Dim xID
Dim xSysDate
Dim xTmpAry()
Dim xTemp

	afInsData = false
	xGyom = split(request("chkGyom"),",")
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	objConn.BeginTrans
	
	xSql = " INSERT INTO KN_問合せ (件名,内容,ﾕｰｻﾞ表示区分,ﾕｰｻﾞID,更新日付,よくある質問フラグ)"
	xSql = xSql & " VALUES ("
	xSql = xSql & " '" & replace(Request("txtDai"),chr(10),"<br>") & "'"
	xSql = xSql & ",'" & replace(Request("txtQuestion"),chr(10),"<br>") & "'"
	xSql = xSql & "," & Request("rdoDisp")
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & xSysDate & "'"
	if Request("chkYokuaru")<>""then
	xSql = xSql & "," & Request("chkYokuaru") & ")"
	else
	xSql = xSql & ", 0 )"
	end if
	objConn.execute xSql

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = " SELECT 問合ID FROM KN_問合せ"
	xSql = xSql & " WHERE 件名 = '" & replace(Request("txtDai"),chr(10),"<br>") & "'"
	xSql = xSql & "   AND ﾕｰｻﾞID= '" & Session("LogonID") & "'"
	xSql = xSql & "   AND 更新日付 = '" & xSysDate & "'"
	
	select case cfMkArraySearchData(xSql,xTemp,xTmpAry,false)
	case SQL_SUCCESS
		xID=xTmpAry(0,0)
	case else
	'エラー
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end select
	
	for xIdx=0 to ubound(xGyom)
		xSql = " INSERT INTO KN_問合業務ﾘﾝｸ (問合ID,業務CD,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " VALUES ("
		xSql = xSql & " " & xID
		xSql = xSql & "," & xGyom(xIdx)
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & xSysDate & "')"

		objConn.execute xSql
	
		if err<>0 then
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end if
	next
	
	objConn.CommitTrans
	
	'ﾒｰﾙ送信
	if CStr(Request("chkMailSend")) = "1" then
		if not afSendMail(0) Then Exit Function
	end if
	
	call asDisplayMsg(1)
	
	afInsData = true

end function
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql
Dim xGyom
Dim xIdx
Dim xSysDate

	afUpdData = false
	xGyom = split(request("chkGyom"),",")
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	'データ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 問合ID "
	xSql = xSql & " FROM KN_問合せ"
	xSql = xSql & " WHERE 問合ID = " & Request("hidID")
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, false)
		Case SQL_NG
			'エラー
			call asDisplayMsg(99)
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Exit Function
		Case SQL_DATA_NONE
			call asDisplayMsg(98)
			Exit Function
	End Select
	'データ有ならトランザクション開始
	objConn.BeginTrans
	
	xSql = " DELETE FROM KN_問合業務ﾘﾝｸ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		call asDisplayMsg(99)
		exit function
	end if
	
	for xIdx=0 to ubound(xGyom)
		xSql = " INSERT INTO KN_問合業務ﾘﾝｸ (問合ID,業務CD,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " VALUES ("
		xSql = xSql & " " & Request("hidID")
		xSql = xSql & "," & xGyom(xIdx)
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & xSysDate & "')"

		objConn.execute xSql
	
		if err<>0 then
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end if
	next
		
	xSql = " UPDATE KN_問合せ SET"
	xSql = xSql & " 件名='" & replace(Request("txtDai"),chr(10),"<br>") & "'"
	xSql = xSql & ",内容='" & replace(Request("txtQuestion"),chr(10),"<br>") & "'"
	xSql = xSql & ",ﾕｰｻﾞ表示区分=" & Request("rdoDisp")
	xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付='" & xSysDate & "'"
	if Request("chkYokuaru")=1 then
		xSql = xSql & ",よくある質問フラグ=1 "
	else
		xSql = xSql & ",よくある質問フラグ=0 "
	end if
	xSql = xSql & " WHERE 問合ID=" & Request("hidID")

	objConn.execute xSql

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if
	
	objConn.CommitTrans
	
	'ﾒｰﾙ送信
	if CStr(Request("chkMailSend")) = "1" then
		if not afSendMail(1) Then Exit Function
	end if
	
	afUpdData = true

end function
%>

<%
function afDelData()
'************************************************************************
'*  関数名　　: afDelData() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql

	afDelData = false

	objConn.BeginTrans

	xSql = " DELETE FROM KN_問合せ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = " DELETE FROM KN_問合業務ﾘﾝｸ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	objConn.CommitTrans
	call asDisplayMsg(5)
	
	afDelData = true

end function
%>

<%
function afInsFile()
'************************************************************************
'*  関数名　　: afInsFile() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql

	afInsFile = false
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 問合ID "
	xSql = xSql & " FROM KN_回答"
	xSql = xSql & " WHERE 問合ID = " & Request("hidID")
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, false)
		Case SQL_NG
			'エラー
			call asDisplayMsg(99)
			Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Exit Function
		Case SQL_DATA_NONE
			call asDisplayMsg(98)
			Exit Function
	End Select
	'データ有ならトランザクション開始
	
	objConn.BeginTrans

	xSql = "UPDATE KN_回答 SET "
	xSql = xSql & " ファイル名 = WM.ファイル名 "
	xSql = xSql & ",添付ファイル = WM.ファイル "
	xSql = xSql & "FROM (SELECT ファイル名,ファイル FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "') WM "
	xSql = xSql & "WHERE 問合ID = " & Request("hidID")

	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = "Delete WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"

	objConn.execute xSql

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if
	
	objConn.CommitTrans

	afInsFile = true

end function
%>

<%
function asGetWMFile()
'************************************************************************
'*  関数名　　: asGetWMFile() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xSql

	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ファイルアップロード ("
	xSql = xSql & "SESSIONID,作成日時,ファイル名,ファイル) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agstrCreateDate & "',ファイル名,添付ファイル "
	xSql = xSql & "FROM KN_回答 "
	xSql = xSql & "WHERE 問合ID = " & Request("hidID")

	objConn.execute xSql

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "(Toukou.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	objConn.CommitTrans
end function
%>

<%
Function afSendMail(xFlg)
'************************************************************************
'*  関数名　　: Function afSendMail() 
'*  版数　　　: 001
'*  機能概要　: 管理者へメールを送信
'*  引数　　　: xFlg 0:問合せ登録 1:問合せ変更 2:回答
'*  戻り値　　: True:送信成功 / False:送信失敗
'*  備考　　　:
'*  更新履歴　: 2011/01/13 Rev 11.1.13 メール送信対応 by M.Iiduka
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xIdx2
Dim xUser()
Dim objBASP
Dim xSubject
Dim xBody
Dim xResult
Dim xFrom_Mail
Dim xRply_To
Dim xTitle
Dim xSubTitle
Dim xMotoData
Dim xUpdData

Dim xSendKubun
Dim xUserName
Dim xDispTarget
Dim xAryKanrenGyom
Dim xKanrenGyom
Dim xYokuaru
Dim xToiawaseTitle
Dim xToiawaseNaiyou
Dim xKaitouNaiyou
Dim xTempFile
Dim xarrTempData()	'データチェック用テーブル
Dim xintTempCnt		'データチェック用カウンタ

	afSendMail = False

	'問合せ？回答？
	if CStr(xFlg) = "2" then
		xSendKubun = 2 '回答
	else
		xSendKubun = 1 '問合せ
	end if
	'■■■ユーザ名
	if trim(SESSION("UserName"))="" then
		xUserName = SESSION("ComName")
	else
		xUserName = SESSION("UserName")
	end if
	'■■■表示対象
	if CStr(Request("rdoDisp"))="1" then
		xDispTarget = "一般"
	else
		xDispTarget = "管理者のみ"
	end if
	'■■■関連業務
	xAryKanrenGyom = split(request("chkGyom"),",")
	xKanrenGyom = ""
	For xIdx = 0 To Ubound(xAryKanrenGyom,1)
		For xIdx2 = 0 To Ubound(apGyomTbl,2)
			if CInt(xAryKanrenGyom(xIdx)) = CInt(apGyomTbl(0,xIdx2)) then
				if CStr(xKanrenGyom) = "" then
					xKanrenGyom = apGyomTbl(1,xIdx2)
				else
					xKanrenGyom = xKanrenGyom & "、" &apGyomTbl(1,xIdx2)
				end if
			end if
		Next
	Next
	'■■■よくある質問
	if Request("chkYokuaru") = ""then
		xYokuaru = "掲載 無"
	else
		xYokuaru = "掲載 有"
	end if
	
	if CStr(xSendKubun) = "2" then '回答
		'■■■問合せ件名
		xToiawaseTitle = replace(Request("hidDai"),chr(10),"  ")
		'■■■問合せ内容
		xToiawaseNaiyou = replace(Request("hidQuestion"),chr(10),"  ")
		'■■■回答内容
		xKaitouNaiyou = replace(Request("txtAnswer"),chr(10),"  ")
		'■■■添付ファイル
		xTempFile = "有"
		xSql = ""
		xSql = xSql & " SELECT * FROM WM_ファイルアップロード "
		xSql = xSql & " WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, false)
		Case SQL_NG	'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSendMail(Toukou.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
			xTempFile = "無"
		End Select	
	else
		'■■■問合せ件名
		xToiawaseTitle = replace(Request("txtDai"),chr(10),"  ")
		'■■■問合せ内容
		xToiawaseNaiyou = replace(Request("txtQuestion"),chr(10),"  ")
	end if

'■■送信元情報■■
	xFrom_Mail = "<" & MAIL_ADDRESS_FROM & ">"
	xRply_To = "<" & MAIL_ADDRESS_FROM & ">"

'■■送信するｱﾄﾞﾚｽを取得■■
	xSql = ""
	xSql = xSql & " SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM Z_FAQ送信ﾒｰﾙ"
	xSql = xSql & " WHERE 送信区分 = 9 OR 送信区分 = " & xFlg
	
	Select Case cfMkArraySearchData(xSql,xCnt,xUser,false)
	Case SQL_NG	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afSendMail(Toukou.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
		Call asDisplayMsg(99)
		Exit Function
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		afSendMail = True
		Exit Function
	End Select

'■■表示するﾃﾞｰﾀをｾｯﾄ■■
	'***** ﾀｲﾄﾙをｾｯﾄ *****
	Select Case CStr(xSendKubun)
	Case "1"
		xTitle = "FAQ問合せ"
	Case else
		xTitle = "FAQ回答"
	End Select
			
	'***** 本文 *****
	xBody = ""
	xBody = xBody & vbCrlf & xUserName & " さんより" & vbCrlf
	Select Case CStr(xFlg)
	Case "0"
		xBody = xBody & "FAQに問合せがありました。" & vbCrlf & vbCrlf
	Case "1"
		xBody = xBody & "FAQに問合せの修正がありました。" & vbCrlf & vbCrlf
	Case else
		xBody = xBody & "FAQに回答がありました。" & vbCrlf & vbCrlf
	End Select
	xBody = xBody & "【表示対象】" & xDispTarget & vbCrlf
	xBody = xBody & "【関連業務】" & xKanrenGyom & vbCrlf
	xBody = xBody & "【よくある質問】" & xYokuaru & vbCrlf & vbCrlf
	xBody = xBody & "【問合せ件名】" & vbCrlf
	xBody = xBody & "  " & xToiawaseTitle & vbCrlf
	xBody = xBody & "【問合せ内容】" & vbCrlf
	xBody = xBody & "  " & xToiawaseNaiyou & vbCrlf
	if CStr(xSendKubun) = "2" then '回答
		xBody = xBody & "【回答内容】" & vbCrlf
		xBody = xBody & "  " & xKaitouNaiyou & vbCrlf
		xBody = xBody & "【添付ファイル】" & xTempFile & vbCrlf
	end if	
	xBody = xBody & vbCrlf & "以上" & vbCrlf
	
'■■該当者へメール送信■■
	Set objBASP = Server.CreateObject("BASP21")
	For xIdx = 0 To Ubound(xUser,2)
		'送信処理
		xResult = objBASP.SendMail(MAIL_SV_ADDRESS, xUser(0,xIdx) & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xTitle, xBody,"")
		xResult = objBASP.Result

		if xResult < 0 then
			Call csOutputLogTxt(err.number, "afSendMail(Toukou.asp):メール送信失敗【メールアドレス】" & xUser(0,xIdx), "Error","FAQ")
		end if
	Next
	Set objBASP=Nothing
	
	afSendMail = True

End Function
%>

<%
function asGotoDisplay()
'************************************************************************
'*  関数名　　: asGotoDisplay() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Ver 001 版数を001とする  by Seike
'************************************************************************
%>
<html>
	<body onload="frmGoDis.submit()">
		<form action="Display.asp" method="post" name="frmGoDis" target="_self">
			<input type="hidden" name="hidPhase" value="<%=PHA_DEFAULTScreen%>">
			<input type="hidden" name="hidID" value="<%=Request("hidID")%>">
			<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
			<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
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
			<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
			<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
			<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
		</form>
	</body>
</html>
<%
end function
%>
