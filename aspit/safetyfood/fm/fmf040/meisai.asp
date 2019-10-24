<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>



<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/20 Ver 001 版数を001とする  by 東嶋

'************************************************************************
Const NAME_MAXLENGTH = "50"		

	Dim agstrResultFlg

	Dim aglngUserId			    'ﾕｰｻﾞID
	Dim aglngKigyoCd			'企業CD
	Dim agstrKigyoNm			'企業名称
	Dim agstrUserNm				'ﾕｰｻﾞ名
	Dim agstrPasswd				'ﾊﾟｽﾜｰﾄﾞ
	Dim agsRiyouUserNm			'利用者区分
	Dim agstrMailAddress		'メールアドレス
	Dim agstrIPadress			'IPアドレス
	Dim agcherKousin			'更新日付
	Dim agcIntKinousu           '使用する機能数
	dim agcIntKinousuchkon      'ﾁｪｯｸが入った機能数
	Dim aglngKaiinCd			    'ﾕｰｻﾞID 
	
	dim apstrKigyouTbl()    '企業テーブル

	Dim apUserIdCnt		'ﾕｰｻﾞｰID検索件数
	Dim apKigyouIdCnt		'企業検索件数
	Dim apstrUserIdTbl()	' ﾕｰｻﾞｰID検索テーブル	
	dim apstrKinouTbl()	' 機能一覧テーブル	


	dim agFirstidx       'コンボボックスのインデックス情報（ｷｬﾝｾﾙ用
	dim afSecondidx      'コンボボックスのインデックス情報（セカンドコンボ
	
	Dim agintPhase				'フェイズ
	
	Dim aglngCnt				'カウンタ
	dim aglngCntFlg				'切り替えフラグ用
	Dim aglngUserCd				'ユーザID

	Dim xTable
	Dim xJotaiKbn
	
	
	call cfFormatNumber
	call asMain	'メイン
	

sub asMain()
	
	if not cfSessionChk then exit sub			'セッションチェック
	
	'ﾌｨｰﾙﾄﾞ項目セット
	if Request("txtKigyoCd") = "" then
		aglngKigyoCd = 0	'企業CD
	else
		aglngKigyoCd = Request("txtKigyoCd")	'企業CD
	end if
	
	aglngUserCd = Session("LogonID")		'ユーザID						
	agintPhase = Request("hidPhase")		'フェイズ設定				
	aglngKaiinCd = Request("txtKaiinCd")
	agcherKousin= cfSetDatetime()'更新日付
	
	' 0:ﾕｰｻﾞｰ選択表示　1:新規登録ｷｬﾝｾﾙ　2:新規登録処理　　3:新規登録　4:削除　　5:更新、削除ｷｬﾝｾﾙ　9:データ更新処理
	if agintPhase = 0 or agintPhase = 3 then
	'明細表示
		call asGetMeisai	
		
	else
		aglngUserId      = Request("TxtlngUserId")
		agstrUserNm      = Request("TxtstrUserNm") 
		agstrKigyoNm     = Request("TxtstrKigyoNm")
		agstrPasswd      = Request("TxtstrPasswd")
		agstrMailAddress = Request("TxtstrMailAddress")
		agstrIPadress    = Request("TxtstrIPadress")
		agsRiyouUserNm   = Request("TxtRiyouUserNm")
		agcIntKinousu = Request("TxtKinouNoSu")
		agcIntKinousuchkon = Request("TxtKinouNoSuchkon")


		select Case agintPhase
		Case 1 
		'更新キャンセル時表示
			agFirstidx = Request("hidcgintFirstidx")
			afSecondidx = Request("hidcgintSecondidx")
			call asGetKigyouName
			call asMeisaiHTML

		case 4
		'削除
			call asSakujyoHTML
		case 5
		
			call asMeisaiHTML
			
		case 2
		'登録
			call asTuikaHTML
		Case 9
		'データ更新終了
			call asKoushinHTML
		End select	
	
	end if	

End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afInputselectindx()
{
	frmKakunin.hidcgintFirstidx.value = frmKakunin.TxtRiyouUserNm.selectedIndex
	frmKakunin.hidcgintSecondidx.value = frmKakunin.txtKigyoCd.selectedIndex
}
function afInputCheck(xDbcount)
{
	var xIdx;
	var xLoopCnt;
	var xIpaddress;
	
	if (frmKakunin.TxtRiyouUserNm.selectedIndex ==0){alert("利用者を選択してください");return false;}
	xLoopCnt=0
	
	if (csFuncChkSyokuzaiCd(frmKakunin.TxtlngUserId,'会員様コード',true)==false){return false;}
	if (afChkStrBlk(frmKakunin.TxtlngUserId,'会員様コード',8,true,true,true)==false){return false;}
	if (afChkStrBlk(frmKakunin.TxtstrUserNm,'会員様名称',255,true,true)==false){return false;}
	
//ﾊﾟｽﾜｰﾄﾞﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(frmKakunin.TxtstrPasswd,'パスワード',true)==false){return false;}
	if (afPassChk()==false){return false;}
	
	if (csFuncChkSyokuzaiCd(frmKakunin.TxtstrMailAddress,'Ｅメール',true)==false){return false;}
	if (afChkStrBlk(frmKakunin.TxtstrMailAddress,'Ｅメール',50,false,true)==false){return false;}
	
	if (afIpaddresschk(frmKakunin.TxtstrIPadress.value)==false){alert("IPアドレスを正しく入力してください");frmKakunin.TxtstrIPadress.focus();return false;}
	
	
	for(xIdx=0;xIdx<xDbcount+1;xIdx++){
	
		if (xDbcount==0){
			if (frmKakunin.chkMenuSiFlg.checked==true){xLoopCnt=1}
		}
		else{
			if (frmKakunin.chkMenuSiFlg[xIdx].checked==true){xLoopCnt=1}
		}
	}
	
	
	if (xLoopCnt==0){alert("項目を一つ以上選択してください");return false;}	
	
	return true;
	
}


function afIpaddresschk(agIpaddressTxt){
	
	var xIpaddresswk;
	var xIdx;

	if (agIpaddressTxt==null){return true;}
	if (agIpaddressTxt==""){return true;}
	
	xIpaddresswk = agIpaddressTxt.split(".");
	
	for(xidx=0;xidx<4;xidx++){
	
	
		if (xIpaddresswk[xidx]==undefined){return false;}
		if (xIpaddresswk[xidx].match(/[^0-9]/g)) {return false;}
		if (xIpaddresswk[xidx]<0){return false;}
		if (xIpaddresswk[xidx]>255){return false;}
		
	}
}



//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//数値チェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}



function afPassChk(){
    var xPwNew = new String(frmKakunin.TxtstrPasswd.value)
    var xlen = xPwNew.length
    var xresult = xPwNew.search(/[^0-9a-zA-Z]/)

    if (xresult >= 0) {
        alert("使用できない文字が含まれています。\nパスワードは半角英数6～8文字で入力して下さい。")
		frmKakunin.TxtstrPasswd.focus();
        return false;
    } else {
        if ((xlen < 6) || (xlen > 8)) {
            alert("パスワードは半角英数6～8文字で入力して下さい。")
			frmKakunin.TxtstrPasswd.focus();
            return false;
        }
    }   
    }


function asjSetSentakux(xIdx,xRow){
	if (xRow!==0){
		if (frmKakunin.chkMenuSiFlg[xIdx].checked==true){
			frmKakunin.hidCheckFlg[xIdx].value="1";
		}else{
			frmKakunin.hidCheckFlg[xIdx].value="0";
		}
	}else{
		if (frmKakunin.chkMenuSiFlg.checked==true){
			frmKakunin.hidCheckFlg.value="1";
		}else{
			frmKakunin.hidCheckFlg.value="0";
		}
	}
}
	

<% call csFuncIsCode %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
<% call csFuncChkZenkaku %>
<% call csFuncChkDate%>
<% call csFuncChkSyokuzaiCd %>
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if


'SQL文作成
	xStr = "SELECT M_FDBﾕｰｻﾞ.ﾕｰｻﾞID, M_FDBﾕｰｻﾞ.ﾕｰｻﾞ名, M_FDBﾕｰｻﾞ.企業CD, M_FDBﾕｰｻﾞ.企業名称, M_FDBﾕｰｻﾞ.ﾊﾟｽﾜｰﾄﾞ, M_FDBﾕｰｻﾞ.利用者区分, "
	xStr = xStr & "M_FDBﾕｰｻﾞ.ﾒｰﾙｱﾄﾞﾚｽ, M_FDBﾕｰｻﾞ.IPｱﾄﾞﾚｽ, M_FDBﾕｰｻﾞ.更新日付 "
	xStr = xStr & "FROM M_FDBﾕｰｻﾞ "
	xStr = xStr & " WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞID ='" & Request("txtKaiinCd") &"'"

'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apUserIdCnt, apstrUserIdTbl, false)
	


	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit sub
		case SQL_DATA_NONE
		
			if agintPhase <> 3 then	'３＝新規登録モード
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
				Call asDisplayMsg(10)
				Exit sub
			end if	
		case else
			aglngUserId      = apstrUserIdTbl(0, 0)
			agstrUserNm      = apstrUserIdTbl(1, 0)
			aglngKigyoCd     = apstrUserIdTbl(2, 0)
			agstrKigyoNm     = apstrUserIdTbl(3, 0)
			agstrPasswd      = apstrUserIdTbl(4, 0)
			agsRiyouUserNm    = apstrUserIdTbl(5, 0)
			agstrMailAddress = apstrUserIdTbl(6, 0)
			agstrIPadress    = apstrUserIdTbl(7, 0)
			agcherKousin     = apstrUserIdTbl(8, 0)
	End Select
	
	call cfCloseDatabase
	
	call asGetKigyouName()
	
	call asMeisaiHTML
	
end sub	


sub asGetKigyouName()
'************************************************************************
'*  関数名　　: asGetKigyouName() 
'*  版数　　　: 001
'*  機能概要　: 企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if



	xstr = "SELECT 0, 99999999, '管理者' FROM M_企業 "
	xstr = xstr & " union "
	xstr = xstr &  "SELECT 1, M_企業.企業CD, M_企業.企業名称 FROM M_企業 "
	xstr = xstr &  "ORDER BY 1,2"

	agstrResultFlg = cfMkArraySearchData(xStr,apKigyouIdCnt, apstrKigyouTbl, false)
	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xstr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit sub
	End Select


	call cfCloseDatabase

end sub
%>

<%
function afGetSyukeiKigyo()
'************************************************************************
'*  関数名　　: function afGetSyukeiKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の集計対象企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
'' add-sta 2006/01/19 by Abe
Dim xTable
'' add-end 2006/01/19 by Abe

	afGetSyukeiKigyo = false

'' chg-sta 2006/01/19 by Abe


	xSql = "select M_" & xTable & "." & xTable & "CD, M_" & xTable & "." & xTable & "名称 "
	xSql = xSql & " from M_" & xTable
	xSql = xSql & " inner join (select 企業CD from D_請求 where 企業区分 = " & aglngUserId
	xSql = xSql & "  and (契約開始日 is not null or 契約開始日 <> '') "
	xSql = xSql & ") as W_D_請求 on M_" & xTable & "." & xTable & "CD = W_D_請求.企業CD "
	xSql = xSql & " where M_" & xTable & "." & xTable & "CD <> " & aglngKigyoCd
	xSql = xSql & " order by M_" & xTable & "." & xTable & "CD asc "

	
	apResultSyukeiKigyo = cfMkArraySearchData(xSql,apSyukeiKigyoCnt,apstrSyukeiKigyoTbl,false)
	select case apResultSyukeiKigyo
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "fmf040")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetSyukeiKigyo = true

End function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apstrEnable
		
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
	dim xFirstid
	dim xSecondid
	if cstr(agFirstidx) ="" then
		xFirstid=0
		xSecondid = 0 
	else
		xFirstid=agFirstidx
		xSecondid = afSecondidx
	end if
	
	
%>
<body >
	<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="txtKaiinCd" value="<%=aglngKaiinCd%>">
		<input type="hidden" name="hidrdoKbn" value="<%= Request("rdoKbn") %>">
		
		<input type="hidden" name="hidcgintFirstidx">
		<input type="hidden" name="hidcgintSecondidx">

<%
	call asFiledHTML
	
	call asGetKinouItiran
	
	if cint(agintPhase) = 1 or cint(agintPhase) = 5  then
		call asKinouTblver2()
	else
		call asKinouTbl
		
	end if
%>
		
	<tr height="27px">
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			<td align="center">
			<% if Request("txtKaiinCd") <> "0" then %>
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="{if(afInputCheck(<%= ubound(apstrKinouTbl,2) %>)==true){frmKakunin.hidPhase.value=9;parent.fraMeisai.frmKakunin.submit();}}" id="btnKoushin"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1" 
					onclick="frmKakunin.reset();"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1" onclick="{frmKakunin.hidPhase.value=4;parent.fraMeisai.frmKakunin.submit();}"></td>			
			<% else %>
					<input type="button" value="登録" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="{if(afInputCheck(<%= ubound(apstrKinouTbl,2) %>)==true){frmKakunin.hidPhase.value=2;afInputselectindx();parent.fraMeisai.frmKakunin.submit();}}" id="btnKoushin"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1" 
					onclick="frmKakunin.reset();csChgSecondListValue(frmKakunin.txtKigyoCd,frmKakunin.TxtRiyouUserNm.selectedIndex,null,true,false,valKigyo,txtKigyo,cntKigyo,0);"></td>
			<%end if     %>

		</table>
		</tr>
		</td>
	</table>
</body>
</html>
<%
End sub
%>
<%
sub asFiledHTML()
'************************************************************************
'*  関数名　　: asFiledHTML 
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
Dim apstrSelected()	'選択用配列
Dim i
Dim xSelect

dim apSelectInd()    '第一セレクトボックス格納テーブル

Dim apintIdx
Dim agintFcZeeKigyoCnt

dim xSelectFlg()
dim xheightSu
xheightSu=28

redim xSelectFlg(2)
xSelectFlg(agFirstidx)="selected"

%>


	<table   cellspacing="0" cellpadding="0" align="center" height="27px" width="650px">
	<tr></tr>
	<%
	if  agintPhase = 0 or agintPhase = 5 then
	%>
	<tr >
		<td align="center" class="tdHead font01" height="<%= xheightSu%>px" width="200px"><font color="white">利用者</font></td>
		<td height="<%= xheightSu%>px" width="50px"></td>
	<%	if clng(agsRiyouUserNm) = 1 then  %>
			<td ><label>管理者</label>	
	<%  else  %>
			<td  ><label>外食企業本部</label>	
	<%  end if %>		
			<input  type="hidden" name="TxtRiyouUserNm" value="<%= agsRiyouUserNm %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center" class="tdHead font01" height="<%= xheightSu%>px" width="200px" style="HEIGHT: 26px" >企業</td>
		<td></td>
		<td ><label><%= agstrKigyoNm %></label>
			<input type="hidden" name="TxtstrKigyoNm" value="<%= agstrKigyoNm %>"></td>
			<input type="hidden" name="txtKigyoCd" value="<%=aglngKigyoCd%>">			
	</tr>
	
	<tr><td height="20px"></td></tr>
	<tr>
		<td align="center"  class="tdHead font01"height="<%= xheightSu%>px" width="200px" style="HEIGHT: 27px"><font color="white">会員様コード</font></td>
		<td></td>
		<td ><label><%= aglngUserId %></label>
			<input type="hidden" name="TxtlngUserId" maxlength="8" value="<%= aglngUserId %>" ></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center"  class="tdHead font01"height="<%= xheightSu%>px" width="200px" style="HEIGHT: 24px"><font color="white" >会員様名称</font></td>
		<td></td>
		<td ><label></label>
			<input type="text" border="1" name="TxtstrUserNm" maxlength="255" value="<%= agstrUserNm %>" style="HEIGHT: 20px; WIDTH: 350px">
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center"  class="tdHead font01"height="<%= xheightSu%>px" width="200px" style="HEIGHT: 24px"><font color="white">パスワード</font></td>
		<td></td>
		<td  ><label></label>
			<input type="text" name="TxtstrPasswd" maxlength="8" value="<%= agstrPasswd %>" style="HEIGHT: 20px; WIDTH: 350px">
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20"></td></td>
	</tr>
	
	<tr><td height="15px"></td><td></td><td><font color="red">注）パスワードは半角英数６～８文字で入力してください。</font></td></tr>
	<tr><td height="10px"></td><td>
	<tr>
		<td align="center" class="tdHead font01"height="<%= xheightSu%>px" width="200px" style="HEIGHT: 27px"><font color="white">Ｅメール</font></td>
		<td></td>
		<td  ><label></label>
			<input type="text" name="TxtstrMailAddress" maxlength="50" value="<%= agstrMailAddress %>"style="HEIGHT: 20px; WIDTH: 350px"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center" class="tdHead font01"height="<%= xheightSu%>px" width="200px" style="HEIGHT: 27px"><font color="white">ＩＰアドレス</font></td>
		<td></td>
		<td ><label></label>
			<input type="text" name="TxtstrIPadress" value="<%= agstrIPadress %>"style="HEIGHT: 20px; WIDTH: 350px"></td>
	</tr><tr>
	</tr>
	<%
	else
	
		redim preserve apSelectInd(0,2)

		apSelectInd(0,0) = "0"
		apSelectInd(0,1) = "1"
		apSelectInd(0,2) = "3"
	
	
		'agintFcZeeKigyoCnt = UBound(apstrKinouTbl, 2) - LBound(apstrKinouTbl, 2) + 1
		cgstrSecondValueNm	= "valKigyo"						'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtKigyo"							'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntKigyo"
						'企業毎店舗リストカウント JAVA格納配列名
		call csMoveArray(apSelectInd,cgintFirst)			'配列セット(店舗)
		call csMoveArray(apstrKigyouTbl,cgintSecond)		'配列セット(企業)
		call csMakeSecondArray(agstrResultFlg,3,0,0,1,2)	'Java配列セット
	

		call csChgSecondListValue

	%>
	<tr>
		<td align="center"  class="tdHead font01" height="<%= xheightSu%>px" width="200px"><font color="white">利用者</font></td>
		<td height="<%= xheightSu%>px" width="50px"></td>
		<td   ><label></label>		
			<select size="1" name="TxtRiyouUserNm" style="HEIGHT: 20px; WIDTH: 350px " 
				onchange="csChgSecondListValue(frmKakunin.txtKigyoCd,this.selectedIndex,null,true,false,valKigyo,txtKigyo,cntKigyo);" >
			
				<option value="" <%=xSelectFlg(0)%>>選択なし</option>
				<option value="1" <%=xSelectFlg(1)%>>管理者</option>
				<option value="3" <%=xSelectFlg(2)%>>外食企業本部</option>
			</select>
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20">
	</tr>
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center"  class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">企業</font></td>
		<td></td>
		<td   ><label></label>
		<input type="hidden" name="TxtstrKigyoNm" >
		<select size="1" name="txtKigyoCd" style="HEIGHT: 20px; WIDTH: 350px">
		
		<% if cint(agintPhase) <> 1  then  %>
				<option value="" >選択なし</option>
		<% else %>
			<% if agFirstidx = 1 then %>
					<option value="99999999" selected >管理者</option>
			<% else %>
			<%  aglngCnt=2
				do until aglngCnt >= apKigyouIdCnt  
					if aglngCnt-2 =cint(afSecondidx)then %>
						<option value="<%= apstrKigyouTbl(1,aglngCnt-1)%>" selected ><%= apstrKigyouTbl(2,aglngCnt-1) %></option>
					<% else %>
						<option value="<%= apstrKigyouTbl(1,aglngCnt-1)%>" ><%= apstrKigyouTbl(2,aglngCnt-1) %></option>
					<%  
				    end if
				aglngCnt = aglngCnt + 1
			loop  %>
			<% end if%>
		<% end if %>
		
		
		</select>
		<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20">
	</tr>
	<tr><td height="20px"></td></tr>
	<tr>
		<td  align="center" class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">会員様コード</font></td>
		<td></td>
		<td   ><label></label>
			<input type="text" name="TxtlngUserId" maxlength="8" value="<%= aglngUserId %>" style="HEIGHT: 20px; WIDTH: 350px">
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20"></td>
	</tr>
	<tr><td height="15px"></td></tr>
	<tr>
		<td align="center" class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">会員様名称</font></td>
		<td></td>
		<td   ><label></label>
			<input type="text" name="TxtstrUserNm" maxlength="255" value="<%= agstrUserNm %>"style="HEIGHT: 20px; WIDTH: 350px" >
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20"></td>
	</tr>
	<tr><td height="15px"></td></tr>
	<tr>
		<td  align="center" class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">パスワード</font></td>
		<td></td>
		<td   ><label></label>
			<input type="text" name="TxtstrPasswd" maxlength="8" value="<%= agstrPasswd %>" style="HEIGHT: 20px; WIDTH: 350px">
			<img SRC="../images/hs-14pt.gif" align="center" HEIGHT="20"></td>
	</tr>
	<tr><td height="15px"></td><td></td><td><font color="red">注）パスワードは半角英数６～８文字で入力してください。</font></td></tr>
	<tr><td height="10px"></td></tr>
	<tr height="27px">
		<td  align="center" class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">Ｅメール</font></td>
		<td></td>
		<td   ><label></label>
			<input type="text" name="TxtstrMailAddress" maxlength="50" value="<%= agstrMailAddress %>"style="HEIGHT: 20px; WIDTH: 350px"></td>
	</tr>
	<tr><td height="15px"></td></tr>
	<tr height="27px">
		<td  align="center" class="tdHead font01"><font color="white" height="<%= xheightSu%>px" width="200px">ＩＰアドレス</font></td>
		<td></td>
		<td   ><label></label>
			<input type="text" name="TxtstrIPadress"value="<%= agstrIPadress %>"style="HEIGHT: 20px; WIDTH: 350px"></td>
	</tr><tr>
	</tr>	
	
	
	<%
	end if
	%>
	
			
	</table>
	
	<%
	%>
	
	<p>

<%
end sub
%>

<%
sub asGetKinouItiran
'************************************************************************
'*  関数名　　: asGetKinouItiran() 
'*  版数　　　: 001
'*  機能概要　: 機能一覧データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************

'on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if


'SQL文作成
	xStr = "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号, M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名, M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ, AAA.ﾕｰｻﾞID "
	xStr = xStr & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ LEFT JOIN "
	xStr = xStr & " (SELECT M_ﾒﾆｭｰ管理.ﾕｰｻﾞID,M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 WHERE M_ﾒﾆｭｰ管理.ﾕｰｻﾞID='" & Request("txtKaiinCd") &"')as AAA "
	xStr = xStr & " ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = AAA.ﾒﾆｭｰ番号 "
	xStr = xStr & " WHERE (((M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ)=1) AND ((AAA.ﾕｰｻﾞID)='" & Request("txtKaiinCd") &"' Or (AAA.ﾕｰｻﾞID) Is Null)) "
	
'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apUserIdCnt, apstrKinouTbl, false)
	


	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit sub
		case  else
			

	End Select
	
	
	
	call cfCloseDatabase

end sub
%>

<%
Sub asKinouTbl()
'************************************************************************
'*  関数名　　: Sub asKinouTbl() 
'*  版数　　　: 001
'*  機能概要　: 機能一覧のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xFont
%>
	<tr>
			</tr>
	<!--機能一覧の作成-->
	
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="600px">
	■使用するメニューを選択してください

	<%
	aglngCnt = 0
	aglngCntFlg = 1
	if Ubound(apstrKinouTbl,2) = 0 then aglngCntFlg = 0
	Do until aglngCnt > ubound(apstrKinouTbl,2) 
	
	%>
	<tr class="tdData">
		<!--チェックボックス-->
		<input type="hidden" name="hidCheckNo" value = "0" >
		<td width="20px" NOWRAP >
		
		<%
		if isnull(apstrKinouTbl(3,aglngCnt)) then			
		%>
			<input type="hidden"  name="hidCheckFlg" value = "0" >
			<input type="checkBox"   name="chkMenuSiFlg" value = "0"  onclick="asjSetSentakux(<%=cint(aglngCnt)%>,<%=cint(aglngCntFlg)%>);">
			
		<%
		else
		%>
			<input type="hidden" name="hidCheckFlg" value = "1" >
			<input type="checkBox" name="chkMenuSiFlg" value = "1" onclick="asjSetSentakux(<%=cint(aglngCnt)%>,<%=cint(aglngCntFlg)%>);" checked >
			
		<%
		end if
		%>
		</td>
		
		
		<td >&nbsp;<font color="Black"><%= apstrKinouTbl(1,aglngCnt) %>
		<input type="hidden" name="hidKinouNo" value = "<%= apstrKinouTbl(0,aglngCnt) %>" ></font></td>
		<!--機能名-->
		<td width="400px" ><font color="Black"><%= apstrKinouTbl(2,aglngCnt) %>
		<input type="hidden" name="hidKinouName" value = "<%= apstrKinouTbl(1,aglngCnt) %>" >
		<input type="hidden" name="hidKinoukoment" value = "<%= apstrKinouTbl(2,aglngCnt) %>" ></font></td>
		

	</tr>
	<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
	
	<input type="hidden" name="hidkensakuSu" value="<%=aglngCnt-1%>">

	</table>
	<!--明細表示-->

	<%
end sub
%>

<%
Sub asKinouTblver2()
'************************************************************************
'*  関数名　　: Sub asKinouTbl() 
'*  版数　　　: 001
'*  機能概要　: 機能一覧のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim xFont
	dim xkinouSumax
	Dim apstrTemp
	dim aglngChkFlg		'チェックフラグ　１＝チェック
	dim agstrKinoNm     '機能名
	dim aglngKinouNo    '機能ナンバー
	dim agIntCotKinou        '機能項目数
	
%>
	<tr>
			</tr>
	<!--機能一覧の作成-->
	
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="600px">
	■使用するメニューを選択してください
	<%
	aglngCnt = 0
	aglngCntFlg = 1
	xkinouSumax = cint(Request("TxtKinouNoSu"))-1
	aglngChkFlg = split(Request("hidCheckFlg"),",")
	if Request("TxtKinouNoSu") = 0 then aglngCntFlg = 0
	Do until aglngCnt > xkinouSumax
	
	%>
	<tr class="tdData">
		<!--チェックボックス-->
		<input type="hidden" name="hidCheckNo" value = "0" >
		
		<td width="20px" NOWRAP >
		
		<%
		if cint(aglngChkFlg(aglngCnt)) = 0 then			
		%>
			<input type="hidden" name="hidCheckFlg" value = "0" >
			<input type="checkBox" name="chkMenuSiFlg" value = "0"  onclick="asjSetSentakux(<%=cint(aglngCnt)%>,<%=cint(aglngCntFlg)%>);">
		<%
		else
		%>
			<input type="hidden" name="hidCheckFlg" value = "1" >
			<input type="checkBox" name="chkMenuSiFlg" value = "1" onclick="asjSetSentakux(<%=cint(aglngCnt)%>,<%=cint(aglngCntFlg)%>);" checked >
			
		<%
		end if
		%>
		</td>
		
		
		<td ><font color="Black"><%= apstrKinouTbl(1,aglngCnt) %></font></td>
		<input type="hidden" name="hidKinouNo" value = "<%= apstrKinouTbl(0,aglngCnt) %>" >
		<!--機能名-->
		<td width="400px" ><font color="Black"><%= apstrKinouTbl(2,aglngCnt) %>
		<input type="hidden" name="hidKinouName" value = "<%= apstrKinouTbl(1,aglngCnt) %>" >
		<input type="hidden" name="hidKinoukoment" value = "<%= apstrKinouTbl(2,aglngCnt) %>" ></font></td>
		

	</tr>
	<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
	
	<input type="hidden" name="hidkensakuSu" value="<%=aglngCnt-1%>">

	</table>
	<!--明細表示-->

	<%
end sub
%>
<%
Sub asTuikaHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ追加時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
dim xxx
dim yyy
dim zzz()
	'exit sub 'test
	
	'on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	
	'SQL文作成
	xStr = "SELECT M_FDBﾕｰｻﾞ.ﾕｰｻﾞID FROM M_FDBﾕｰｻﾞ WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞID='" & aglngUserId & "'"  
	
	xxx = cfMkArraySearchData(xStr,yyy, zzz, false)


	Select Case xxx
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit sub
		case SQL_DATA_NONE
		
		
		case else
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			call asDisplayMsg(7)
			exit sub
	end select
	


		'新規追加処理
		xstr = "INSERT INTO M_FDBﾕｰｻﾞ ( ﾕｰｻﾞID, 企業CD, 企業名称, ﾕｰｻﾞ名, ﾊﾟｽﾜｰﾄﾞ, 利用者区分, ﾒｰﾙｱﾄﾞﾚｽ , IPｱﾄﾞﾚｽ, 更新日付 ) "
		xStr = xStr & "SELECT "
		xStr = xStr & "  '" & aglngUserId & "',"
		xStr = xStr & "  " & aglngKigyoCd & ","
		xStr = xStr & "  '" & agstrKigyoNm & "', "
		xStr = xStr & "  '" & agstrUserNm & "',"
		xStr = xStr & "  '" & agstrPasswd & "',"
		xStr = xStr & "  " & agsRiyouUserNm & ","
		xStr = xStr & "  '" & agstrMailAddress & "', "
		xStr = xStr & "  '" & agstrIPadress & "',"
		xStr = xStr & " '" & agcherKousin & "'"
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		xstr = "DELETE FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & aglngUserId & "' AND 企業CD=" & aglngKigyoCd 
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		
		dim aglngCnt
		dim agstrNokinou
		
		agstrNokinou = split(Request("TxtKinouNo"),",")
		aglngCnt = 0
		
		if cint(agcIntKinousuchkon) <> 0 then
			Do until aglngCnt > (cint(agcIntKinousuchkon) - 1)
		
				xstr = "INSERT INTO M_ﾒﾆｭｰ管理 ( 企業CD, ﾕｰｻﾞID, ﾒﾆｭｰ番号, 更新ﾕｰｻﾞID, 更新日付 ) "
				xStr = xStr & "SELECT "
				xStr = xStr & "" & aglngKigyoCd & ", "'企業CD
				xStr = xStr & "'" & aglngUserId & "', "'ﾕｰｻﾞID
				xStr = xStr & "" & agstrNokinou(aglngCnt) & ", "'ﾒﾆｭｰ番号
				xStr = xStr & "'" & aglngUserCd & "', "'更新ﾕｰｻﾞID
				xStr = xStr & "'" & agcherKousin & "' "'更新日付
				
					objConn.EXECUTE xStr,apintRecCont

					'HTML作成
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit sub
					else
				'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(6)
					end if
					
				aglngCnt = aglngCnt + 1
		
			Loop
				
		end if



			
	
	call cfCloseDatabase
End sub
%>

<%
Sub asSakujyoHTML()
'************************************************************************
'*  関数名　　: Sub asSakujyoHTML() 
'*  版数　　　: 001
'*  機能概要　: データ追加時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			

	'exit sub 'test
	
	'on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	

		'新規追加処理
		xstr = "DELETE FROM M_FDBﾕｰｻﾞ WHERE ﾕｰｻﾞID='" & aglngUserId & "' AND 企業CD=" & aglngKigyoCd & ""

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		xstr = "DELETE FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & aglngUserId & "' AND 企業CD=" & aglngKigyoCd & ""
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		




		
	
	
	call cfCloseDatabase
End sub
%>



<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	
	'exit sub 'test
	
	'on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	

	'SQL文作成
	xStr = "SELECT M_FDBﾕｰｻﾞ.ﾕｰｻﾞID FROM M_FDBﾕｰｻﾞ WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞID='" & aglngUserId & "'"
	objRS.Open xStr,objConn,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then

	else
		'データ更新
		xStr = " UPDATE M_FDBﾕｰｻﾞ "
		xStr = xStr & " set " 
		'xStr = xStr & " 企業CD = '" & aglngKigyoCd & "',"
		'xStr = xStr & " 企業名称 = '" & agstrKigyoNm & "', "
		xStr = xStr & " ﾕｰｻﾞ名 = '" & agstrUserNm & "',"
		xStr = xStr & " ﾊﾟｽﾜｰﾄﾞ = '" & agstrPasswd & "',"
		'xStr = xStr & " 利用者区分 = " & agsRiyouUserNm & ","
		xStr = xStr & " ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrMailAddress & "',"
		xStr = xStr & " IPｱﾄﾞﾚｽ = '" & agstrIPadress & "',"
		xStr = xStr & " 更新日付 ='" & agcherKousin & "'"
		xStr = xStr & " WHERE ﾕｰｻﾞID='" & aglngUserId & "'"

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		
		'Request("TxtKinouNo")
		
		xstr = "DELETE FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & aglngUserId & "' AND 企業CD=" & aglngKigyoCd & ""
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
		
		
		dim aglngCnt
		dim agstrNokinou
		
		agstrNokinou = split(Request("TxtKinouNo"),",")
		aglngCnt = 0
		
		if cint(agcIntKinousuchkon) <> 0 then
			Do until aglngCnt > (cint(agcIntKinousuchkon) - 1)
		
				xstr = "INSERT INTO M_ﾒﾆｭｰ管理 ( 企業CD, ﾕｰｻﾞID, ﾒﾆｭｰ番号, 更新ﾕｰｻﾞID, 更新日付 ) "
				xStr = xStr & "SELECT "
				xStr = xStr & "" & aglngKigyoCd & ", "'企業CD
				xStr = xStr & "'" & aglngUserId & "', "'ﾕｰｻﾞID
				xStr = xStr & "" & agstrNokinou(aglngCnt) & ", "'ﾒﾆｭｰ番号
				xStr = xStr & "'" & aglngUserCd & "', "'更新ﾕｰｻﾞID
				xStr = xStr & "'" & agcherKousin & "' "'更新日付
				
					objConn.EXECUTE xStr,apintRecCont

					'HTML作成
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit sub
					else
				'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(6)
					end if
					
				aglngCnt = aglngCnt + 1
		
			Loop
				
		end if



		
	end if
	
	
	call cfCloseDatabase
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "会員様コード「" & aglngUserId & "」　は登録済みです"
	Case 8
		apstrMsg = "マスタが登録されていません"
	Case 9
		apstrMsg = "マスタが登録されていません"
	Case 10
		apstrMsg = "選択されたユーザーは削除されています"
		
	case 50
		apstrMsg = "企業" & aglngKigyoCd & "　は、削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
	
	<body >
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	
	<% 

End sub
%>


<script language="JavaScript">
<!--
var subWin

		function asOpenMenuCopySubWin(){

	var url	
	var option
	
	option = 'width=1000,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open('','subWindow',option)
	frmPop.submit();
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
-->
</script>
