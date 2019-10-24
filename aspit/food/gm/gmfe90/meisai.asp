<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->


<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 複写登録ﾊﾞｸﾞ修正,識別番号を自動採番から手入力に変更 by 大庭
'*  更新履歴　　　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応 by 土井
'************************************************************************

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintPhase					'ﾌｪｰｽﾞ
	Dim aglngSikibetuCd				'ﾁﾗｼ識別番号
	Dim agstrTirasiNm				'ﾁﾗｼ名称
	Dim agintSetteiTaisyo			'設定対象区分
	Dim agstrGetHansokuData()		'選択データ（配列）		Rev 9.6.25
	Dim aglngGyotaiCode				'業態コード				Rev 9.6.25
	Dim agstrGyotaiName				'業態名称				Rev 9.6.25
	Dim aglngTenpoCode				'店舗コード				Rev 9.6.25
	Dim agstrTenpoName				'店舗名称				Rev 9.6.25
	Dim aglngTotalGyotaiData		'業態データレコード数
	Dim agstrGetGyotaiData()		'業態データ（配列）
	Dim agintResultGyotaiData		'業態データ抽出結果
	Dim aglngTotalTenpoData			'店舗データレコード数
	Dim agstrGetTenpoData()			'店舗データ（配列）
	Dim agintResultTenpoData		'店舗データ抽出結果
	Dim aglngTotalZenTenpoData		'全店舗データレコード数(1件)
	Dim agstrGetZenTenpoData()		'全店舗データ（配列）
	Dim agintResultZenTenpoData		'全店舗データ抽出結果
	Dim agintYear_S					'開始日付(年)
	Dim agintMonth_S				'開始日付(月)
	Dim agintDate_S					'開始日付(日)
	Dim agintYear_E					'終了日付(年)
	Dim agintMonth_E				'終了日付(月)
	Dim agintDate_E					'終了日付(日)
	Dim agintHaihuKbn				'配布区分　		Rev 9.6.25
	Dim agstrOrderby				'表示優先順位　	Rev 9.6.25
	Dim agstrUserID					'ユーザID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim agstrZenGyotaiCdData		'全業態CDデータ(キャンセル表示用)
	Dim agstrZenGyotaiNmData		'全業態名称データ(キャンセル表示用)
	Dim agintCnlselKbn				'選択区分(業態、店舗のｾﾚｸﾄﾎﾞｯｸｽ選択有無)
	Dim agstrZenTenpoCdData			'全店舗CDデータ(キャンセル表示用)
	Dim agstrZenTenpoNmData			'全店舗名称データ(キャンセル表示用)
	Dim agstrCnlselTaisyoGyotaiCd	'全業態CDデータ(キャンセル時ループ用)
	Dim agstrCnlselTaisyoGyotaiNm	'全業態名称データ(キャンセル時ループ用)
	Dim agstrCnlselTaisyoTenpoCd	'全店舗CDデータ(キャンセル時ループ用)
	Dim agstrCnlselTaisyoTenpoNm	'全店舗名称データ(キャンセル時ループ用)
	Dim agstrSaisin					'自動採番取得番号
	Dim agintSyokiSetteiTaisyo		'設定対象区分(更新用初期設定)
	Dim agintSyokiHaihuKbn			'配布区分(更新用初期設定)
	Dim agintSyokiYear_S			'開始日付(年)(更新用初期設定)
	Dim agintSyokiMonth_S			'開始日付(月)(更新用初期設定)
	Dim agintSyokiDate_S			'開始日付(日)(更新用初期設定)
	Dim agintSyokiYear_E			'終了日付(年)(更新用初期設定)
	Dim agintSyokiMonth_E			'終了日付(月)(更新用初期設定)
	Dim agintSyokiDate_E			'終了日付(日)(更新用初期設定)
	Dim agSyokiTaisyoNm				'選択名称(更新用初期設定)
	Dim agSyokiTaisyoKbn			'選択区分(更新用初期設 業態、店舗のｾﾚｸﾄﾎﾞｯｸｽ選択有無)
	Dim agstrSyokiTirasiNm			'ﾁﾗｼ名称(更新用初期設定)
	Dim agintFukusyaFlg				'複写時用キャンペーンデータベース登録ﾌﾗｸﾞ
	Dim agintSeniPhase				'0:ｷｬﾝﾍﾟｰﾝ商品設定遷移無 , 1:有
	Dim agstrWKDatetime				'ｷｬﾝﾍﾟｰﾝ商品設定ﾜｰｸ作成時間
	Dim agstrSessionID
	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	agintSetteiTaisyo = Trim(Request("hidSetteiTaisyo"))		'設定対象
	aglngSikibetuCd = Request("hidSikibetuCd")					'ﾁﾗｼ識別番号
	agstrTirasiNm = Request("hidTirasiNm")						'ﾁﾗｼ名称
	agstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	agstrDateTime = cfSetDatetime								'現在日時
	if request("hidDateTime")<>"" then
		agstrWKDateTime = request("hidDateTime")				'ｷｬﾝﾍﾟｰﾝ商品設定ﾜｰｸ作成時間
	else
		agstrWKDateTime = cfSetDatetime
	end if
	aglngKigyoCd = Session("wk_ComCD")							'ログイン企業CD
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	'フェイズ設定
	agintPhase = Request("hidPhase")
	if request("hidSeniPhase")<>"" then
		agintSeniPhase = request("hidSeniPhase")
	else
		agintSeniPhase = 5
	end if
	if request("hidSetteiTaisyo")<>"" then
		agintSetteiTaisyo=request("hidSetteiTaisyo")
	else
		agintSetteiTaisyo=0
	end if
	if request("hidFukusyaFlg")<>"" then
		agintFukusyaFlg=request("hidFukusyaFlg")
	else
		agintFukusyaFlg=0
	end if
  'Rev 9.6.25 配布区分/優先順位追加 Start
	if request("hidrdoHaihuKbn")<>"" then
		agintHaihuKbn=request("hidrdoHaihuKbn")
	else
		agintHaihuKbn=0
	end if
	if request("hidOrderby")<>"" then
		agstrOrderby=request("hidOrderby")
	else
		agstrOrderby=""
	end if
  'Rev 9.6.25 End

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if

	select Case agintPhase
		Case 0
		'明細表示
			call asGetMeisai
		Case 1
		'更新キャンセル時表示
			aglngGyotaiCode=Trim(Request("hidGyotaiCd"))
			aglngTenpoCode=Trim(Request("hidTenpoCd"))
			agstrGyotaiName=Trim(Request("hidselTaisyoNm"))
			agstrTenpoName=Trim(Request("hidselTaisyoNm"))
			call asMeisaiHTML
		Case 2
		'新規登録
			call asGetShinkiMeisai
		Case 3
		'登録キャンセル時表示
			call asShinkiHTML	
		Case 4
		'複写登録			
			call asShinkiHTML
		Case 5
		'削除キャンセル時
			aglngGyotaiCode=Trim(Request("hidGyotaiCd"))
			aglngTenpoCode=Trim(Request("hidTenpoCd"))
			agstrGyotaiName=Trim(Request("hidselTaisyoNm"))
			agstrTenpoName=Trim(Request("hidselTaisyoNm"))
			call asMeisaiHTML
		Case 7
		'削除処理
			call asDelete
		Case 8
		'登録処理
			call asInsert
		Case 9
		'更新処理
			call afUpdate
		
	End select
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
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
function afTaisyoDataSet(xValue)
{
// innerHTML初期表示
var xHTML = ""
var xjGyotaiDataCd
var xjGyotaiDataNm
var xjTenpoDataCd
var xjTenpoDataNm
var xjSyokiselTaisyo=""
var xjSyokiselKbn=""

<%	Dim xIdx

	select case agintPhase
		case "0","2"
%>		switch(xValue){
			case 0:
				xHTML = "<table WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
				xHTML=xHTML+ "<tr><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>業態名</font></td>"
				xHTML=xHTML+ "<td bgcolor='<% = MASTER_TABLE_FIELD %>'>"
				//xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'size=3  multiple>"
				xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'>"
			<% for xIdx=0 to aglngTotalGyotaiData-1	%>
				<% if agintPhase=0 then	%>	
					<% if (agstrGetGyotaiData(2,xIdx)<>"") then	%>
						<% if cint(agstrGetGyotaiData(8,xIdx))=0 then %>
							xHTML=xHTML+ "<option value=<%=agstrGetGyotaiData(0,xIdx)%> selected><%=agstrGetGyotaiData(1,xIdx)%></option>"
						<% end if %>
					<% else	%>
						xHTML=xHTML+ "<option value=<%=agstrGetGyotaiData(0,xIdx)%>><%=agstrGetGyotaiData(1,xIdx)%></option>"
					<% end if %>
				<% else	%>
					xHTML=xHTML+ "<option value=<%=agstrGetGyotaiData(0,xIdx)%>><%=agstrGetGyotaiData(1,xIdx)%></option>"
				<% end if	%>	
			<% next	%>	
				xHTML=xHTML+ "</select></td></tr></table>"
				idTaisyoData.innerHTML=xHTML
				frmKakunin.hidSetteiTaisyo.value=xValue
				break;				
			case 1:
				xHTML = "<table WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
				xHTML=xHTML+ "<tr><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>店舗名</font></td>"
				xHTML=xHTML+ "<td bgcolor=<% = MASTER_TABLE_FIELD %>>"
				//xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'size=3  multiple>"
				xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'>"
<%				for xIdx=0 to aglngTotalTenpoData-1	
					if agintPhase=0 then
						if agstrGetTenpoData(2,xIdx)<>"" then	%>
							xHTML=xHTML+ "<option value=<%=agstrGetTenpoData(0,xIdx)%> selected><%=agstrGetTenpoData(1,xIdx)%>"
<%						else	%>
							xHTML=xHTML+ "<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%>"
<%						end if
					else
%>						xHTML=xHTML+ "<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%>"
<%					end if
				next	%>
				xHTML=xHTML+ "</select></td></tr></table>"
				idTaisyoData.innerHTML=xHTML
				break;
			case 2:
			<% if cint(agintPhase)=2 then	%>
				frmKakunin.selTaisyo.disabled = true;
				frmKakunin.hidSetteiTaisyo.value=xValue
			<% end if	%>
				break;
		}
<%	case else	%>	
		switch(xValue){
			case 0:
				xHTML = "<table WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
				xHTML=xHTML+ "<tr><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>業態名</font></td>"
				xHTML=xHTML+ "<td bgcolor='<% = MASTER_TABLE_FIELD %>'>"
				//xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'size=3  multiple>"
				xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'>"
			<% for xIdx=0 to Ubound(agstrCnlselTaisyoGyotaiCd)	%>
				<% if cint(agintSetteiTaisyo)=0 then	%>
					<% if cint(agintCnlselKbn(xIdx))=1 then %>
					xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoGyotaiCd(xIdx)%> selected><%=agstrCnlselTaisyoGyotaiNm(xIdx)%></option>"
					<% else	%>
					xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoGyotaiCd(xIdx)%>><%=agstrCnlselTaisyoGyotaiNm(xIdx)%></option>"
					<% end if %>
				<% else	%>
					xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoGyotaiCd(xIdx)%>><%=agstrCnlselTaisyoGyotaiNm(xIdx)%></option>"
				<% end if	%>
			<% next	%>	
				xHTML=xHTML+ "</select></td></tr></table>"
				idTaisyoData.innerHTML=xHTML
				break;				
			case 1:
				xHTML = "<table WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
				xHTML=xHTML+ "<tr><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>店舗名</font></td>"
				xHTML=xHTML+ "<td bgcolor=<% = MASTER_TABLE_FIELD %>>"
				//xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'size=3  multiple>"
				xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'>"
<%				for xIdx=0 to Ubound(agstrCnlselTaisyoTenpoCd)
					if cint(agintSetteiTaisyo)=1 then
						if cint(agintCnlselKbn(xIdx))=1 then	%>
							xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoTenpoCd(xIdx)%> selected><%=agstrCnlselTaisyoTenpoNm(xIdx)%>"
<%						else	%>
							xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoTenpoCd(xIdx)%>><%=agstrCnlselTaisyoTenpoNm(xIdx)%>"
<%						end if
					else	%>
						xHTML=xHTML+ "<option value=<%=agstrCnlselTaisyoTenpoCd(xIdx)%>><%=agstrCnlselTaisyoTenpoNm(xIdx)%>"
<%					end if
				next	%>
				xHTML=xHTML+ "</select></td></tr></table>"
				idTaisyoData.innerHTML=xHTML
				break;
		}
<%	end select	%>

}
	
//ブラウザの戻るボタンを無効化
history.forward();

//更新データチェック
function afChkKakunin(xBtnPhase)
{
	<%'xBtnPhase : 0:登録　1:更新 %>

	//ブランクチェック
	if (xBtnPhase==0){	
		if (csFuncIsBlank(frmKakunin.hidSikibetuCd,'識別番号')==false){return false;}
	}
	if (xBtnPhase==0){	
		if (frmKakunin.hidSetteiTaisyo.value==0){
			if (frmKakunin.selTaisyo.value==""){
				alert("業態を選択して下さい");
				frmKakunin.selTaisyo.focus();
				return false;
			}
		}
		if (frmKakunin.hidSetteiTaisyo.value==1){
			if (frmKakunin.selTaisyo.value==""){
				alert("店舗を選択して下さい");
				frmKakunin.selTaisyo.focus();
				return false;
			}
		}
	}
	
	//識別番号
	if (csFuncToHankaku(frmKakunin.hidSikibetuCd)==false){return false;}
	<% csIsNumeric "frmKakunin.hidSikibetuCd" %>
	if (ChkMinus(frmKakunin.hidSikibetuCd)==false){return false;}
	if (csFuncChkLength(frmKakunin.hidSikibetuCd,8)==false){return false;}
	if (eval(frmKakunin.hidSikibetuCd.value)==0){
		alert("チラシ識別番号=0は設定できません");
		frmKakunin.hidSikibetuCd.focus();
		return false;
	}
	if (eval(frmKakunin.hidSikibetuCd.value)<1){
		alert("チラシ識別番号は小数点設定できません");
		frmKakunin.hidSikibetuCd.focus();
		return false;
	}
		
	//年部分全角→半角
	if (csFuncToHankaku(frmKakunin.txtYear_S)==false){return false;}
	if (csFuncToHankaku(frmKakunin.txtYear_E)==false){return false;}
	//数値チェック
	<% csIsNumeric "document.frmKakunin.txtYear_S" %>
	<% csIsNumeric "document.frmKakunin.txtYear_E" %>
	<% csIsNumeric "document.frmKakunin.txtOrderby" %>	//Rev 9.6.25 表示優先順位
	//マイナス値チェック
	if (ChkMinus(frmKakunin.txtYear_S)==false){return false;}
	if (ChkMinus(frmKakunin.txtYear_E)==false){return false;}
	if (ChkMinus(frmKakunin.txtOrderby)==false){return false;}
	if (eval(frmKakunin.txtOrderby.value)<1){
		alert("表示優先順位は小数点設定できません");
		frmKakunin.txtOrderby.focus();
		return false;
	}
	//文字数制限
	if (csFuncChkLength(frmKakunin.hidTirasiNm,50)==false){return false;}	
	if (csFuncIsBlank(frmKakunin.hidTirasiNm,'ﾁﾗｼ名称')==false){return false;}
	//日付入力有無チェック
	if (frmKakunin.txtYear_S.value=="" || frmKakunin.selMonth_S.value=="" || frmKakunin.selDate_S.value==""){
		if (frmKakunin.txtYear_S.value==""){
			alert("開始日付を入力して下さい");
			frmKakunin.txtYear_S.focus();
			return false;
		}
		if (frmKakunin.selMonth_S.value==""){
			alert("開始日付を選択して下さい");
			frmKakunin.selMonth_S.focus();
			return false;
		}
		if (frmKakunin.selDate_S.value==""){
			alert("開始日付を選択して下さい");
			frmKakunin.selDate_S.focus();
			return false;
		}
	}
	//文字数チェック
	if (frmKakunin.txtYear_S.value.length!=4){
		alert("開始年数が適切ではありません");
		frmKakunin.txtYear_S.focus();	
		return false;
	}
	if (frmKakunin.txtYear_E.value!="" || frmKakunin.selMonth_E.value!="" || frmKakunin.selDate_E.value!=""){
		if (frmKakunin.txtYear_E.value==""){
			alert("終了日付を入力して下さい");
			frmKakunin.txtYear_E.focus();
			return false;
		}
		if (frmKakunin.selMonth_E.value==""){
			alert("終了日付を選択して下さい");
			frmKakunin.selMonth_E.focus();
			return false;
		}
		if (frmKakunin.selDate_E.value==""){
			alert("終了日付を選択して下さい");
			frmKakunin.selDate_E.focus();
			return false;
		}
		//文字数チェック
		if (frmKakunin.txtYear_E.value.length!=4){
			alert("終了年数が適切ではありません");
			frmKakunin.txtYear_E.focus();
			return false;
		}
	}
	//日付妥当性チェック
	<% csChkDate "frmKakunin.txtYear_S","frmKakunin.selMonth_S","frmKakunin.selDate_S" %>
	if (frmKakunin.txtYear_E.value!=""){
		<% csChkDate "frmKakunin.txtYear_E","frmKakunin.selMonth_E","frmKakunin.selDate_E" %>
	}

	//日付範囲チェック
	<% csDatecompare "frmKakunin.txtYear_S","frmKakunin.selMonth_S","frmKakunin.selDate_S","frmKakunin.txtYear_E","frmKakunin.selMonth_E","frmKakunin.selDate_E" %>
			
	//文字数チェック
	
	
	return true;
}
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>
<% call csFuncChkDate%>
<% call csFuncChkLength%>

//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

function afTaisyoChk(){
	//ブランクチェック  ｷｬﾝﾍﾟｰﾝ商品設定遷移用
	if (frmKakunin.hidSetteiTaisyo.value!=2){
		if (frmKakunin.hidSetteiTaisyo.value==0){
			if (frmKakunin.selTaisyo.value==""){
				alert("業態を選択して下さい");
				frmKakunin.selTaisyo.focus();
				return false;
			}
		}
		if (frmKakunin.hidSetteiTaisyo.value==1){
			if (frmKakunin.selTaisyo.value==""){
				alert("店舗を選択して下さい");
				frmKakunin.selTaisyo.focus();
				return false;
			}
		}
	}
	return true;
}

function afselTaisyoNmSet(xTaisyoKbn){
var jIdx=""
var jSelNm=""
var jSelCd=""
var jCnlselTenpoNm=""
var jCnlselTenpoCd=""
var jSelKbn=""
var jCnlselGyotaiNm=""
var jCnlselGyotaiCd=""
var jSelGyotaiKbn=""


	if (frmKakunin.selTaisyo!=undefined){
		for (jIdx=0;jIdx<frmKakunin.selTaisyo.length;jIdx++){
			if (frmKakunin.selTaisyo[jIdx].selected){
				jSelNm=jSelNm+","+frmKakunin.selTaisyo[jIdx].text;
				jSelCd=jSelCd+","+frmKakunin.selTaisyo[jIdx].value;
				jSelKbn=jSelKbn+","+"1";
			}else{
				jSelKbn=jSelKbn+","+"0";
			}
		}
		frmKakunin.hidselTaisyoNm.value=jSelNm.substr(1)
		frmKakunin.hidselTaisyoCd.value=jSelCd.substr(1)
		frmKakunin.hidCancelselKbn.value=jSelKbn.substr(1)
	}
}

function afselTaisyoSetDel()
{

}

function afReset()
{
	afTaisyoDataSet(<%=agintSetteiTaisyo%>);
}

//Rev 9.6.25 ADD
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKakunin.txtYear_S","document.frmKakunin.selMonth_S","document.frmKakunin.selDate_S","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKakunin.txtYear_E","document.frmKakunin.selMonth_E","document.frmKakunin.selDate_E","YoubiTo" %>
	return true;
}

//Rev 9.6.25 ADD
//複写登録ﾎﾟｯﾌﾟｱｯﾌﾟ
function asSubWinOpen(apSikibetuCD,apSetteiTaisyo,apGyotaiCD,apTenpoCD)
{
	var url
	var option

	url = 'pop_default.asp?hidPhase=0&hidSikibetuCd=' + apSikibetuCD + '&hidSetteiTaisyo=' + apSetteiTaisyo + '&hidGyotaiCD=' + apGyotaiCD + '&hidTenpoCD=' + apTenpoCD;
	option = 'width=920,height=700,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=no'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
function asSubWinClose()
{
    if(window.subWin)subWin.close();
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************
Dim xIdx
Dim xResult
Dim xSql
Dim xTemp

'全ﾁﾗｼ選択用(始)
Dim apSentakuflg			'業態 or 店舗ﾃﾞｰﾀ確認フラグ(1:業態,2:店舗)
Dim apSyokiGyotaiKbn		'業態選択区分
Dim apSyokiTenpoKbn			'店舗選択区分

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99,0)
		exit sub
	end if

'Rev 9.6.25 Edit Start
	'ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "SELECT M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,業態名称,店舗名称,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,配布区分,表示優先順位 "
	xSql = xSql & "FROM M_販促ﾁﾗｼ "
	xSql = xSql & "LEFT JOIN M_業態 ON M_販促ﾁﾗｼ.企業CD=M_業態.企業CD AND M_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
	xSql = xSql & "LEFT JOIN M_店舗 ON M_販促ﾁﾗｼ.企業CD=M_店舗.企業CD AND M_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
	xSql = xSql & "WHERE M_販促ﾁﾗｼ.企業CD = " & Session("WK_ComCD") & " AND ﾁﾗｼ識別番号 = " & aglngSikibetuCd & " "
	xSql = xSql & "AND M_販促ﾁﾗｼ.業態CD = " & Trim(clng(Request("hidGyotaiCd"))) & " AND M_販促ﾁﾗｼ.店舗CD = " & Trim(clng(Request("hidTenpoCd"))) & " "
	select case cfMkArraySearchData(xSql,xTemp,agstrGetHansokuData,false)						
		case SQL_DATA_DEL,SQL_DATA_NONE
			call asDisplayMsg(7,7)
			call cfCloseDatabase
			exit sub
		case SQL_NG
			call csOutputLogTxt(Err.Number,"asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
			call asDisplayMsg(99,0)
			call cfCloseDatabase
			exit sub
	end select
	
	'変数にセット
	aglngGyotaiCode=agstrGetHansokuData(0,xIdx)
	aglngTenpoCode=agstrGetHansokuData(1,xIdx)
	agstrGyotaiName=agstrGetHansokuData(2,xIdx)
	agstrTenpoName=agstrGetHansokuData(3,xIdx)
	agstrTirasiNm=agstrGetHansokuData(5,xIdx)
	agintYear_S=left(agstrGetHansokuData(6,xIdx),4)
	agintMonth_S=mid(agstrGetHansokuData(6,xIdx),6,2)
	agintDate_S=right(agstrGetHansokuData(6,xIdx),2)
	agintYear_E=left(agstrGetHansokuData(7,xIdx),4)
	agintMonth_E=mid(agstrGetHansokuData(7,xIdx),6,2)
	agintDate_E=right(agstrGetHansokuData(7,xIdx),2)
	agintHaihuKbn=agstrGetHansokuData(8,xIdx)
	agstrOrderby=agstrGetHansokuData(9,xIdx)
	
	if aglngGyotaiCode="0" and aglngTenpoCode="0" then
		agintSetteiTaisyo = 2
	elseif aglngGyotaiCode="0" and aglngTenpoCode<>"0" then
		agintSetteiTaisyo = 1
	else
		agintSetteiTaisyo = 0
	end if
		
'	xStr ="select M_業態.業態CD,業態名称,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,配布区分,表示優先順位,M_販促ﾁﾗｼ.店舗CD " 
'	xStr = xStr & " from (select 企業CD,業態CD,業態名称 FROM M_業態 WHERE 企業CD= " & Session("WK_ComCD")
'	xStr = xStr & " )M_業態 left join "
'	xStr = xStr & "	(select 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態cd,店舗cd,販促開始,販促終了,配布区分,表示優先順位 "
'	xStr = xStr & "		from M_販促ﾁﾗｼ where 企業CD = " & Session("WK_ComCD") & " and ﾁﾗｼ識別番号 = " & aglngSikibetuCd
'	xStr = xStr & " )M_販促ﾁﾗｼ on "
'	xStr = xStr & "  M_業態.企業CD=M_販促ﾁﾗｼ.企業CD AND "
'	xStr = xStr & "  M_業態.業態CD=M_販促ﾁﾗｼ.業態CD "
'	xStr = xStr & " ORDER BY M_業態.業態CD "
'	'検索データの取得
'	agintResultGyotaiData = cfMkArraySearchData(xStr,aglngTotalGyotaiData,agstrGetGyotaiData,false)
'	select case agintResultGyotaiData						
'		case SQL_DATA_DEL,SQL_DATA_NONE
''			call asDisplayMsg(8,0)
'			call cfCloseDatabase
'			exit sub
'		case SQL_NG
'			call csOutputLogTxt(Err.Number,"asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			call asDisplayMsg(99,0)
'			call cfCloseDatabase
'			exit sub
'	end select	
'	xStr ="select M_店舗.店舗CD,M_店舗.店舗名称,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,配布区分,表示優先順位,M_販促ﾁﾗｼ.業態CD " 
'	xStr = xStr & " from (select 企業CD,店舗CD,店舗名称,業態CD "
'	xStr = xStr & "		from M_店舗 where 企業CD= " & Session("WK_ComCD") & " and 店舗区分=0 "
'	xStr = xStr & " )M_店舗 left join "
'	xStr = xStr & "	(select 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態cd,店舗cd,販促開始,販促終了,配布区分,表示優先順位 "
'	xStr = xStr & "		from M_販促ﾁﾗｼ where 企業CD = " & Session("WK_ComCD") & " and ﾁﾗｼ識別番号 = " & aglngSikibetuCd
'	xStr = xStr & " )M_販促ﾁﾗｼ on "
'	xStr = xStr & "  M_店舗.企業CD=M_販促ﾁﾗｼ.企業CD and "
'	xStr = xStr & "  M_店舗.店舗CD=M_販促ﾁﾗｼ.店舗CD  "
'	xStr = xStr & " ORDER BY M_店舗.店舗CD "				
'	'検索データの取得
'	agintResultTenpoData = cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrGetTenpoData,false)
'	select case agintResultZenTenpoData
'		case SQL_DATA_DEL,SQL_DATA_NONE
'			call asDisplayMsg(9,0)
'			call cfCloseDatabase
'			exit sub
'		case SQL_NG
'			call csOutputLogTxt(Err.Number,"asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			call asDisplayMsg(99,0)
'			call cfCloseDatabase
'			exit sub
'	end select		
'	if agintSetteiTaisyo=2 or agintSetteiTaisyo=3 then
'		xStr ="select ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,配布区分,表示優先順位 " 
'		xStr = xStr & " from M_販促ﾁﾗｼ "
'		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and ﾁﾗｼ識別番号 = " & aglngSikibetuCd
'		'検索データの取得
'		agintResultZenTenpoData = cfMkArraySearchData(xStr,aglngTotalZenTenpoData,agstrGetZenTenpoData,false)
'		select case agintResultZenTenpoData
'			case SQL_DATA_DEL,SQL_DATA_NONE
'				call asDisplayMsg(7,7)
'				call cfCloseDatabase
'				exit sub
'			case SQL_NG
'				call csOutputLogTxt(Err.Number,"asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'				call asDisplayMsg(99,0)
'				call cfCloseDatabase
'				exit sub
'		end select
'	end if
'	apSentakuflg=0
'	for xIdx=0 to aglngTotalGyotaiData-1
'		if agstrGetGyotaiData(2,xIdx)<>"" then
'			agstrTirasiNm=agstrGetGyotaiData(3,xIdx)
'			agintYear_S=left(agstrGetGyotaiData(4,xIdx),4)
'			agintMonth_S=mid(agstrGetGyotaiData(4,xIdx),6,2)
'			agintDate_S=right(agstrGetGyotaiData(4,xIdx),2)
'			agintYear_E=left(agstrGetGyotaiData(5,xIdx),4)
'			agintMonth_E=mid(agstrGetGyotaiData(5,xIdx),6,2)
'			agintDate_E=right(agstrGetGyotaiData(5,xIdx),2)
'			agintHaihuKbn=agstrGetGyotaiData(6,xIdx)
'			agstrOrderby=agstrGetGyotaiData(7,xIdx)
'			agstrZenGyotaiCdData=agstrZenGyotaiCdData & "," & agstrGetGyotaiData(0,xIdx)
'			agstrZenGyotaiNmData=agstrZenGyotaiNmData & "," & agstrGetGyotaiData(1,xIdx)
'			agSyokiTaisyoNm=agSyokiTaisyoNm & "," & agstrGetGyotaiData(1,xIdx)
'			apSyokiGyotaiKbn	= apSyokiGyotaiKbn & "," & "1"
'			if cint(agstrGetGyotaiData(8,xIdx))<>0 then
'				agintSetteiTaisyo=1
'			else
'				agintSetteiTaisyo=0
'			end if						
'			apSentakuflg=1
'		else
'			agstrZenGyotaiCdData=agstrZenGyotaiCdData & "," & agstrGetGyotaiData(0,xIdx)
'			agstrZenGyotaiNmData=agstrZenGyotaiNmData & "," & agstrGetGyotaiData(1,xIdx)
'			apSyokiGyotaiKbn	= apSyokiGyotaiKbn & "," & "0"
'		end if
'	next						
'	for xIdx=0 to aglngTotalTenpoData-1
'		if agstrGetTenpoData(2,xIdx)<>"" then
'			agstrTirasiNm=agstrGetTenpoData(3,xIdx)
'			agintYear_S=cint(left(agstrGetTenpoData(4,xIdx),4))
'			agintMonth_S=cint(mid(agstrGetTenpoData(4,xIdx),6,2))
'			agintDate_S=cint(right(agstrGetTenpoData(4,xIdx),2))
'			agintYear_E=cint(left(agstrGetTenpoData(5,xIdx),4))
'			agintMonth_E=cint(mid(agstrGetTenpoData(5,xIdx),6,2))
'			agintDate_E=cint(right(agstrGetTenpoData(5,xIdx),2))
'			agintHaihuKbn=agstrGetTenpoData(6,xIdx)
'			agstrOrderby=agstrGetTenpoData(7,xIdx)
'			agstrZenTenpoCdData=agstrZenTenpoCdData & "," & agstrGetTenpoData(0,xIdx)
'			agstrZenTenpoNmData=agstrZenTenpoNmData & "," & agstrGetTenpoData(1,xIdx)
'			apSyokiTenpoKbn	= apSyokiTenpoKbn & "," & "1"						
'			agintSetteiTaisyo=1
'			agSyokiTaisyoNm=agSyokiTaisyoNm & "," & agstrGetTenpoData(1,xIdx)
'			apSentakuflg=2
'		else
'			agstrZenTenpoCdData=agstrZenTenpoCdData & "," & agstrGetTenpoData(0,xIdx)
'			agstrZenTenpoNmData=agstrZenTenpoNmData & "," & agstrGetTenpoData(1,xIdx)
'			apSyokiTenpoKbn	= apSyokiTenpoKbn & "," & "0"		
'		end if
'	next
'	if apSentakuflg=0 then
'		if agintSetteiTaisyo=2 or agintSetteiTaisyo=3 then
'			agstrTirasiNm=agstrGetZenTenpoData(1,0)
'			agintYear_S=cint(left(agstrGetZenTenpoData(2,0),4))
'			agintMonth_S=cint(mid(agstrGetZenTenpoData(2,0),6,2))
'			agintDate_S=cint(right(agstrGetZenTenpoData(2,0),2))
'			agintYear_E=cint(left(agstrGetZenTenpoData(3,0),4))
'			agintMonth_E=cint(mid(agstrGetZenTenpoData(3,0),6,2))
'			agintDate_E=cint(right(agstrGetZenTenpoData(3,0),2))
'			agintHaihuKbn=agstrGetZenTenpoData(4,0)
'			agstrOrderby=agstrGetZenTenpoData(5,0)
'			agintSetteiTaisyo=2
'		else
'			call asDisplayMsg(7,7)
'			call cfCloseDatabase
'			exit sub
'		end if
'	elseif apSentakuflg=1 then
'		agSyokiTaisyoKbn=apSyokiGyotaiKbn
'	elseif apSentakuflg=2 then
'		agSyokiTaisyoKbn=apSyokiTenpoKbn
'	end if						
'	agstrZenGyotaiCdData=mid(agstrZenGyotaiCdData,2)
'	agstrZenGyotaiNmData=mid(agstrZenGyotaiNmData,2)
'	agstrZenTenpoCdData=mid(agstrZenTenpoCdData,2)
'	agstrZenTenpoNmData=mid(agstrZenTenpoNmData,2)
	agintSyokiSetteiTaisyo = agintSetteiTaisyo			'設定対象(初期)
	agintSyokiHaihuKbn = agintHaihuKbn
	agintSyokiYear_S=agintYear_S
	agintSyokiMonth_S=agintMonth_S
	agintSyokiDate_S=agintDate_S
	agintSyokiYear_E=agintYear_E
	agintSyokiMonth_E=agintMonth_E
	agintSyokiDate_E=agintDate_E
	agstrSyokiTirasiNm=agstrTirasiNm
'	agSyokiTaisyoKbn=mid(agSyokiTaisyoKbn,2)		'選択対象区分(最初にカンマついてるので,mid)
	agSyokiTaisyoNm=mid(agSyokiTaisyoNm,2)			'選択対象区分(最初にカンマついてるので,mid)

'Rev 9.6.25 End

	call cfCloseDatabase

	call asMeisaiHTML
	
end sub
%>
<%
sub asGetShinkiMeisai()
'************************************************************************
'*  関数名　　: asGetShinkiMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 閉店店舗対応  by 土井
'************************************************************************
Dim xIdx
Dim apSentakuflg
Dim xTemp
Dim xTempData()
Dim xTo
Dim xGatsudo
Dim xBaseDate

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99,0)
		exit sub
	end if

  'Rev 9.6.25 Start
	'業態データ取得
	xStr = "SELECT M_業態.業態CD,M_業態.業態名称 FROM M_業態 "
	xStr = xStr & "WHERE M_業態.企業CD = " & Session("WK_ComCD") & " ORDER BY M_業態.業態CD"	
	agintResultGyotaiData=cfMkArraySearchData(xStr,aglngTotalGyotaiData,agstrGetGyotaiData,false)		 
	select case agintResultGyotaiData
	case SQL_NG
		call csOutputLogTxt(Err.Number,"asGetShinkiMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		call asDisplayMsg(99,0)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(8,0)
		call cfCloseDatabase
		exit sub
	case SQL_SUCCESS
	end select

	'本日月度の最終日取得(決算日より求める)
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
		call csOutputLogTxt(Err.Number,"asGetShinkiMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		call asDisplayMsg(99,0)
		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
		xBaseDate = format(Now(),"yyyy/mm/dd")
	case SQL_SUCCESS
		call csGetGetudo(format(Now(),"yyyy/mm/dd"),xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
		call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),xBaseDate,xTo)
	end select

	'店舗データ取得(閉店店舗対応)
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
    xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & xBaseDate & "'"
	xStr = xStr & " AND M_店舗.企業CD = " & Session("WK_ComCD") & " AND M_店舗.店舗区分 = 0"
	xStr = xStr & " ORDER BY M_店舗.店舗CD"
	agintResultTenpoData = cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrGetTenpoData,false)
	select case agintResultTenpoData
	case SQL_NG
		call csOutputLogTxt(Err.Number,"asGetShinkiMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		call asDisplayMsg(99,0)
		call cfCloseDatabase
		exit sub				
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(9,0)
		call cfCloseDatabase
		exit sub
	case SQL_SUCCESS
	end select

'	xStr = "select 業態CD,業態名称  from  M_業態 where 企業CD=" & Session("WK_ComCD") & " order by 業態CD "			
'	agintResultGyotaiData = cfMkArraySearchData(xStr,aglngTotalGyotaiData,agstrGetGyotaiData,false)
'	select case agintResultGyotaiData
'		case SQL_DATA_DEL,SQL_DATA_NONE
'			call asDisplayMsg(8,0)
'			call cfCloseDatabase
'			exit sub
'		case SQL_NG
'			call csOutputLogTxt(Err.Number,"asGetShinkiMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			call asDisplayMsg(99,0)
'			call cfCloseDatabase
'			exit sub
'	end select
'			
'	xStr = "select 店舗CD,店舗名称 from M_店舗 where 企業CD=" & Session("WK_ComCD") & " and 店舗区分=0 order by 店舗CD"	
'	agintResultTenpoData = cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrGetTenpoData,false)
'	select case agintResultTenpoData
'		case SQL_DATA_DEL,SQL_DATA_NONE
'			call asDisplayMsg(9,0)
'			call cfCloseDatabase
'			exit sub
'		case SQL_NG
'			call csOutputLogTxt(Err.Number,"asGetShinkiMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			call asDisplayMsg(99,0)
'			call cfCloseDatabase
'			exit sub				
'	end select

  'Rev 9.6.25 End			
			
	for xIdx=0 to aglngTotalGyotaiData-1
		agstrZenGyotaiCdData=agstrZenGyotaiCdData & "," & agstrGetGyotaiData(0,xIdx)
		agstrZenGyotaiNmData=agstrZenGyotaiNmData & "," & agstrGetGyotaiData(1,xIdx)
	next
	for xIdx=0 to aglngTotalTenpoData-1
		agstrZenTenpoCdData=agstrZenTenpoCdData & "," & agstrGetTenpoData(0,xIdx)
		agstrZenTenpoNmData=agstrZenTenpoNmData & "," & agstrGetTenpoData(1,xIdx)
	next
			
	agintSetteiTaisyo="0"
	agintYear_S=left(agstrDateTime,4)
	agintMonth_S=mid(agstrDateTime,6,2)
	agintDate_S=mid(agstrDateTime,9,2)
	
	agstrZenGyotaiCdData=mid(agstrZenGyotaiCdData,2)
	agstrZenGyotaiNmData=mid(agstrZenGyotaiNmData,2)
	agstrZenTenpoCdData=mid(agstrZenTenpoCdData,2)
	agstrZenTenpoNmData=mid(agstrZenTenpoNmData,2)	
	agintHaihuKbn=0
	
	call cfCloseDatabase
	call asShinkiHTML
	
end sub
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
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************

Dim apstrEnable
Dim xIdx
Dim apstrSetteiTaisyoKbnChecked(2)
Dim apstrHaihuKbnChecked(1)

	if (agintPhase=1 or agintPhase=5) then	'キャンセル時
		agstrCnlselTaisyoGyotaiCd=split(request("hidCancelselTaisyoGyotaiCd"),",")
		agstrCnlselTaisyoGyotaiNm=split(request("hidCancelselTaisyoGyotaiNm"),",")
		agstrCnlselTaisyoTenpoCd=split(request("hidCancelselTaisyoTenpoCd"),",")
		agstrCnlselTaisyoTenpoNm=split(request("hidCancelselTaisyoTenpoNm"),",")
		agSyokiTaisyoKbn=request("hidSyokiTaisyoKbn")	'選択可否(初期データ保存用)
		if agintPhase<>5 then
			
			agintYear_S=request("txtYear_S")
			agintMonth_S=request("selMonth_S")
			agintDate_S=request("selDate_S")
			agintYear_E=request("txtYear_E")
			agintMonth_E=request("selMonth_E")
			if agintMonth_E="" then	'終了日の月 "空白"→"99"で終了日がnull判断
				agintMonth_E=99
			end if				
			agintDate_E=request("selDate_E")	
			agintCnlselKbn=split(request("hidCancelselKbn"),",")
			agintHaihuKbn=request("hidrdoHaihuKbn")
		else
			agintYear_S=request("hidSyokiYear_S")
			agintMonth_S=request("hidSyokiMonth_S")
			agintDate_S=request("hidSyokiDate_S")
			agintYear_E=request("hidSyokiYear_E")
			agintMonth_E=request("hidSyokiMonth_E")
			agintDate_E=request("hidSyokiDate_E")
			agintHaihuKbn=agintHaihuKbn
			agintCnlselKbn=split(agSyokiTaisyoKbn,",")		'選択可否(ﾙｰﾌﾟ用)
			agstrTirasiNm=request("hidSyokiTirasiNm")
		end if
		agintSyokiHaihuKbn=request("hidSyokiHaihuKbn")
		agstrZenGyotaiCdData=request("hidCancelselTaisyoGyotaiCd")
		agstrZenGyotaiNmData=request("hidCancelselTaisyoGyotaiNm")
		agstrZenTenpoCdData=request("hidCancelselTaisyoTenpoCd")
		agstrZenTenpoNmData=request("hidCancelselTaisyoTenpoNm")		
		agintSyokiSetteiTaisyo=request("hidSyokiSetteiTaisyo")
		agSyokiTaisyoNm=request("hidSyokiselTaisyo")	
		agintSyokiYear_S=request("hidSyokiYear_S")
		agintSyokiMonth_S=request("hidSyokiMonth_S")
		agintSyokiDate_S=request("hidSyokiDate_S")
		agintSyokiYear_E=request("hidSyokiYear_E")
		agintSyokiMonth_E=request("hidSyokiMonth_E")
		agintSyokiDate_E=request("hidSyokiDate_E")
		agstrSyokiTirasiNm=request("hidSyokiTirasiNm")
	end if
	for xIdx=0 to 2
		apstrSetteiTaisyoKbnChecked(xIdx) = ""
	next
	for xIdx=0 to 1
		apstrHaihuKbnChecked(xIdx) = ""
	next
	'apstrSetteiTaisyoKbnChecked(agintSetteiTaisyo) = "checked"
	apstrHaihuKbnChecked(agintHaihuKbn) = "checked"
	
	'HTML作成
	call asHTML_HEADDER
	
%>
<body onunload="asSubWinClose();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="580px" height="26px" ALIGN="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
					bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">識別番号</font>
				</td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngSikibetuCd %>
				<input type="hidden" name="hidSikibetuCd" value="<% = aglngSikibetuCd %>">
				</td>
			</tr>
			<tr>
				<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">チラシ名称</font>
				</td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="hidTirasiNm" value="<% = agstrTirasiNm %>" style="HEIGHT: 22px; WIDTH: 463px" maxlength="50">
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定対象</font>
				</td>
				<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% select case agintSetteiTaisyo	%>
				<% case 0	%>
					&nbsp;業態</td>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名</font></td>
					<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=agstrGyotaiName%></td>
					<input type="hidden" name="hidGTCode" value="<%=aglngGyotaiCode%>">
					<input type="hidden" name="hidselTaisyoCd" value="<%=aglngGyotaiCode%>">
					<input type="hidden" name="hidselTaisyoNm" value="<%=agstrGyotaiName%>">
				<% case 1	%>
					&nbsp;店舗</td>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
					<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=agstrTenpoName%></td>
					<input type="hidden" name="hidGTCode" value="<%=aglngTenpoCode%>">
					<input type="hidden" name="hidselTaisyoNm" value="<%=agstrTenpoName%>">
					<input type="hidden" name="hidselTaisyoCd" value="<%=aglngTenpoCode%>">
				<% case 2	%>	
					&nbsp;全店</td>
					<input type="hidden" name="hidGTCode" value="0">
				<% end select	%>	
				<input type="hidden" name="hidSetteiTaisyo" value="<% = agintSetteiTaisyo %>">
			</tr>
			</table>
			<!-- <div id="idTaisyoData" ></div> -->
			<table WIDTH="580px" height="26px" ALIGN="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">期間</font>
				</td>
				<td  NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
				<input type="text" name="txtYear_S" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
				<select name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 12	%>
						<% if (xIdx = cint(agintMonth_S)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select>&nbsp;月&nbsp;
				<select name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 31	%>
						<% if (xIdx = cint(agintDate_S)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select>&nbsp;日&nbsp;&nbsp;～
				<br>
			<% if cint(agintMonth_E)<>99 then	%>
				<input type="text" name="txtYear_E" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
				<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 12	%>
						<% if (xIdx = cint(agintMonth_E)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select>&nbsp;月&nbsp;
				<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 31	%>
						<% if (xIdx = cint(agintDate_E)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select>&nbsp;日		
			<% else	%>
				<input type="text" name="txtYear_E" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">年&nbsp;
				<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 12	%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% next %>
				</select>&nbsp;月&nbsp;
				<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% for xIdx = 1 to 31	%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% next %>							
				</select>&nbsp;日	
			<% end if	%>	
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">配布区分</font>
				</td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="rdoHaihuKbn" value="0" <%=apstrHaihuKbnChecked(0)%> onclick="hidrdoHaihuKbn.value=this.value">配布する&nbsp;
				<input type="radio" name="rdoHaihuKbn" value="1" <%=apstrHaihuKbnChecked(1)%> onclick="hidrdoHaihuKbn.value=this.value">配布しない
				<input type="hidden" name="hidrdoHaihuKbn" value="<%=agintHaihuKbn%>">
				</td>					
			</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示優先順位</font>
				</td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if agstrOrderby="9999" then agstrOrderby="" end if %>
				<input type="text" name="txtOrderby" value="<%=agstrOrderby%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" 
						maxlength="4" onchange="hidOrderby.value=this.value">
				<input type="hidden" name="hidOrderby" value="<%=agstrOrderby%>">
				</td>
			</tr>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr>
				<td>
				<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;frmKakunin.hidSeniPhase.value=5;
							 afselTaisyoNmSet(frmKakunin.hidSetteiTaisyo);if (afChkKakunin(1)){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
				<td>
				<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
				<td align="center">
				<input type="button" value="ｷｬﾝﾍﾟｰﾝ商品設定" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin(1)){afselTaisyoNmSet(frmKakunin.hidSetteiTaisyo);frmKakunin.hidPhase.value=10;frmKakunin.hidSeniPhase.value=2;frmKakunin.hidKyanpenTourokuFlg.value=1;frmKakunin.submit();}" id="button2" name="button2" <%=apstrEnable%>></td>
				<td>
				<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afselTaisyoSetDel();frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2"></td>
				<td align="center">
				<!-- Rev 9.6.25 edit -->
				<!-- <input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td> -->
				<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="asSubWinOpen(<%=aglngSikibetuCd%>,<%=agintSetteiTaisyo%>,<%=aglngGyotaiCode%>,<%=aglngTenpoCode%>);" id="button2" name="btnCopyAdd"></td>
			</tr>
			</table>

				<input type="hidden" name="hidselTaisyoCd" value="<%=request("hidselTaisyoCd")%>">
<!--				<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=agstrZenGyotaiCdData%>">
				<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=agstrZenGyotaiNmData%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=agstrZenTenpoCdData%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=agstrZenTenpoNmData%>">
				<input type="hidden" name="hidCancelselKbn" value="<%=request("agSyokiTaisyoKbn")%>"> -->
				<input type="hidden" name="hidSyokiselTaisyo" value="<%=agSyokiTaisyoNm%>">
				<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=agintSyokiSetteiTaisyo%>">
				<input type="hidden" name="hidSyokiHaihuKbn" value="<%=agintSyokiHaihuKbn%>">
				<input type="hidden" name="hidSyokiYear_S" value="<%=agintSyokiYear_S%>">
				<input type="hidden" name="hidSyokiMonth_S" value="<%=agintSyokiMonth_S%>">
				<input type="hidden" name="hidSyokiDate_S" value="<%=agintSyokiDate_S%>">
				<input type="hidden" name="hidSyokiYear_E" value="<%=agintSyokiYear_E%>">
				<input type="hidden" name="hidSyokiMonth_E" value="<%=agintSyokiMonth_E%>">
				<input type="hidden" name="hidSyokiDate_E" value="<%=agintSyokiDate_E%>">
				<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=agSyokiTaisyoKbn%>"> 
				<input type="hidden" name="hidSyokiTirasiNm" value="<%=agstrSyokiTirasiNm%>"> 
				<input type="hidden" name="hidSeniPhase" value="<%=agintSeniPhase%>">
				<input type="hidden" name="hidDateTime" value="<% = agstrWKDateTime%>">
				<input type="hidden" name="hidFukusyaTirasiCd" value="<%=aglngSikibetuCd%>">
				<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
				<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=request("hidKyanpenKaiheiFlg")%>">
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************
'HTML作成
	
Dim apstrEnable
Dim xIdx
Dim apstrSetteiTaisyoKbnChecked(2)
Dim apstrHaihuKbnChecked(1)

	if (agintPhase=3 or agintPhase=4) then	'キャンセル時 or 複写時
		agstrCnlselTaisyoGyotaiCd=split(request("hidCancelselTaisyoGyotaiCd"),",")
		agstrCnlselTaisyoGyotaiNm=split(request("hidCancelselTaisyoGyotaiNm"),",")
		agstrCnlselTaisyoTenpoCd=split(request("hidCancelselTaisyoTenpoCd"),",")
		agstrCnlselTaisyoTenpoNm=split(request("hidCancelselTaisyoTenpoNm"),",")
		agstrZenGyotaiCdData=request("hidCancelselTaisyoGyotaiCd")
		agstrZenGyotaiNmData=request("hidCancelselTaisyoGyotaiNm")
		agstrZenTenpoCdData=request("hidCancelselTaisyoTenpoCd")
		agstrZenTenpoNmData=request("hidCancelselTaisyoTenpoNm")
		agintCnlselKbn=split(request("hidCancelselKbn"),",")
		agstrSyokiTirasiNm=request("hidSyokiTirasiNm")
		agintHaihuKbn=request("hidrdoHaihuKbn")
		if agintPhase=4 then
			agSyokiTaisyoKbn=request("hidSyokiTaisyoKbn")	
			agintSyokiHaihuKbn=request("hidSyokiHaihuKbn")			
			agintSetteiTaisyo=request("hidSyokiSetteiTaisyo")
			agSyokiTaisyoNm=request("hidSyokiselTaisyo")	
			agintYear_S=request("hidSyokiYear_S")
			agintMonth_S=request("hidSyokiMonth_S")
			agintDate_S=request("hidSyokiDate_S")
			agintYear_E=request("hidSyokiYear_E")
			agintMonth_E=request("hidSyokiMonth_E")
			agintDate_E=request("hidSyokiDate_E")			
			agintCnlselKbn=split(agSyokiTaisyoKbn,",")
			agstrTirasiNm=request("hidSyokiTirasiNm")
			agintFukusyaFlg=1
		else	
			agintYear_S=request("txtYear_S")
			agintMonth_S=request("selMonth_S")
			agintDate_S=request("selDate_S")
			agintYear_E=request("txtYear_E")
			agintMonth_E=request("selMonth_E")
			if agintMonth_E="" then
				agintMonth_E=99
			end if
			agintDate_E=request("selDate_E")
			agintFukusyaFlg=request("hidFukusyaFlg")
		end if
	end if

	'設定対象データセット
	for xIdx=0 to 2
		apstrSetteiTaisyoKbnChecked(xIdx) = ""
	next
	apstrSetteiTaisyoKbnChecked(agintSetteiTaisyo) = "checked"
	'配布区分データセット
	for xIdx=0 to 1
		apstrHaihuKbnChecked(xIdx) = ""
	next
	apstrHaihuKbnChecked(agintHaihuKbn) = "checked"

	'HTML作成
	call asHTML_HEADDER
	
%>
<body onload="afTaisyoDataSet(<%=agintSetteiTaisyo%>);">
	<table align="center" height="100%" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
	<td NOWRAP align="center">			
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">識別番号</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidSikibetuCd" value="<%=request("hidSikibetuCd")%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" maxlength="8">
			</td>
		</tr>
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">チラシ名称</font>
			</td>
			<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidTirasiNm" value="<% = agstrTirasiNm %>" style="HEIGHT: 22px; WIDTH: 463px" maxlength="50">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">設定対象</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoSetteiTaisyo" value="0" <%=apstrSetteiTaisyoKbnChecked(0)%> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(0);">業態&nbsp;
			<input type="radio" name="rdoSetteiTaisyo" value="1" <%=apstrSetteiTaisyoKbnChecked(1)%> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(1);">店舗&nbsp;
			<input type="radio" name="rdoSetteiTaisyo" value="2" <%=apstrSetteiTaisyoKbnChecked(2)%> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(2);if(frmKakunin.selTaisyo!=undefined){selTaisyo.disabled=true;}">全店
			<input type="hidden" name="hidSetteiTaisyo" value="<% = agintSetteiTaisyo %>">
			</td>
		</tr>
		</table>
		<div id="idTaisyoData" ></div>
		<table WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">期間</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
			<input type="text" name="txtYear_S" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			<select name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 12	%>
					<% if (xIdx = cint(agintMonth_S)) then %>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 31	%>
					<% if (xIdx = cint(agintDate_S)) then %>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;日&nbsp;&nbsp;～
			<br>
			<% if cint(agintMonth_E)<>99 then	%>
			<input type="text" name="txtYear_E" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 12	%>
					<% if (xIdx = cint(agintMonth_E)) then %>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 31	%>
					<% if (xIdx = cint(agintDate_E)) then %>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% end if %>		
				<% next %>							
			</select>&nbsp;日	
			<% else	%>
			<input type="text" name="txtYear_E" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">年&nbsp;
			<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 12	%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx = 1 to 31	%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% next %>							
			</select>&nbsp;日
			<% end if	%>	
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配布区分</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoHaihuKbn" value="0" <%=apstrHaihuKbnChecked(0)%> onclick="hidrdoHaihuKbn.value=this.value">配布する&nbsp;
			<input type="radio" name="rdoHaihuKbn" value="1" <%=apstrHaihuKbnChecked(1)%> onclick="hidrdoHaihuKbn.value=this.value">配布しない
			<input type="hidden" name="hidrdoHaihuKbn" value="<%=agintHaihuKbn%>">
			</td>					
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示優先順位</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtOrderby" value="<%=request("hidOrderby")%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" 
					maxlength="4" onchange="hidOrderby.value=this.value">
			<input type="hidden" name="hidOrderby" value="<%=Request("hidOrderby")%>">
			</td>
		</tr>
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr>
			<td>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
					 afselTaisyoNmSet(frmKakunin.hidSetteiTaisyo);if (afChkKakunin(0)){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1">

			</td>
			<td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="afReset();">
			</td>
			<% if cint(agintPhase)<>4 then %>
				<% if Trim(agintFukusyaFlg)<>"1" then %>
				<td>
				<input type="button" value="ｷｬﾝﾍﾟｰﾝ商品設定" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin(0)){afselTaisyoNmSet(frmKakunin.hidSetteiTaisyo);frmKakunin.hidPhase.value=11;frmKakunin.hidSeniPhase.value=1;frmKakunin.hidKyanpenTourokuFlg.value=1;frmKakunin.submit();}" id="button2" name="button2">
				</td>
				<% end if %>
			<% end if %>
		</tr>
		</table>
		<!-- hidden項目値 -->
		<input type="hidden" name="hidselTaisyoNm">
		<input type="hidden" name="hidselTaisyoCd" value="<%=request("hidselTaisyoCd")%>">
		<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=agstrZenGyotaiCdData%>">
		<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=agstrZenGyotaiNmData%>">
		<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=agstrZenTenpoCdData%>">
		<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=agstrZenTenpoNmData%>">
		<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
		<input type="hidden" name="hidSyokiYear_S" value="<%=agintSyokiYear_S%>">
		<input type="hidden" name="hidSyokiMonth_S" value="<%=agintSyokiMonth_S%>">
		<input type="hidden" name="hidSyokiDate_S" value="<%=agintSyokiDate_S%>">
		<input type="hidden" name="hidSyokiYear_E" value="<%=agintSyokiYear_E%>">
		<input type="hidden" name="hidSyokiMonth_E" value="<%=agintSyokiMonth_E%>">
		<input type="hidden" name="hidSyokiDate_E" value="<%=agintSyokiDate_E%>">
		<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=agSyokiTaisyoKbn%>">
		<input type="hidden" name="hidSyokiHaihuKbn" value="<%=agintSyokiHaihuKbn%>">
		<input type="hidden" name="hidSyokiselTaisyo" value="<%=agSyokiTaisyoNm%>">
		<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=agintSyokiSetteiTaisyo%>">
		<input type="hidden" name="hidSyokiTirasiNm" value="<%=agstrSyokiTirasiNm%>">
		<input type="hidden" name="hidFukusyaFlg" value="<%=agintFukusyaFlg%>">
		<input type="hidden" name="hidSeniPhase" value="<%=agintSeniPhase%>">
		<input type="hidden" name="hidDateTime" value="<% = agstrWKDateTime%>">
		<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
		<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
		<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=request("hidKyanpenKaiheiFlg")%>">
	</form>
	</td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate() 
'*  版数　　　: 001
'*  機能概要　: データ更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************
Dim xStr
Dim xCnt
Dim apstrFromDate
Dim apstrToDate
Dim xIdx
Dim apintOrderby		'Rev 9.6.25 add

	afUpdate=false

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99,0)
		exit function
	end if

	apstrFromDate=request("txtYear_S") & "/" & right("0" & request("selMonth_S"),2) & "/" & right("0" & request("selDate_S"),2)
	if request("txtYear_E")<>"" then
		apstrToDate=request("txtYear_E") & "/" & right("0" & request("selMonth_E"),2) & "/" & right("0" & request("selDate_E"),2)
	else
		apstrToDate="9999/99/99"
	end if

	'Rev 9.6.25 
	if Request("hidOrderby")<>"" then
		apintOrderby = 	clng(Request("hidOrderby"))
	else
		apintOrderby = 9999
	end if
	
	objConn.BeginTrans
	
	'Rev 9.6.25
	'xStr = "delete from M_販促ﾁﾗｼ where 企業CD=" & aglngKigyoCd & " and ﾁﾗｼ識別番号=" & request("hidSikibetuCd")
	xStr = "DELETE FROM M_販促ﾁﾗｼ WHERE 企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号=" & request("hidSikibetuCd")
	xStr = xStr & " AND 業態CD=" & Trim(clng(Request("hidGyotaiCd"))) & " AND 店舗CD=" & Trim(clng(Request("hidTenpoCd"))) 
	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit function
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
'Rev 9.6.25 Edit Start
	xStr = "insert into M_販促ﾁﾗｼ ("
	xStr = xStr & "  企業CD "
	xStr = xStr & ", 業態CD "
	xStr = xStr & ", 店舗CD "
	xStr = xStr & ", 販促開始 "
	xStr = xStr & ", 販促終了 "
	xStr = xStr & ", ﾁﾗｼ識別番号 "
	xStr = xStr & ", ﾁﾗｼ名称 "
	xStr = xStr & ", ﾁﾗｼ区分 "
	xStr = xStr & ", 配布区分 "
	xStr = xStr & ", 表示優先順位 "
	xStr = xStr & ", ﾕｰｻﾞID "
	xStr = xStr & ", 更新日付) "
	xStr = xStr & " values ( "
	xStr = xStr & aglngKigyoCd
	select case request("hidSetteiTaisyo")
		case 0
			'xStr = xStr & "," & clng(Request("hidselTaisyoCd"))
			xStr = xStr & "," & clng(Request("hidGyotaiCd"))
			xStr = xStr & ",0 "
		case 1	
			xStr = xStr & ",0 "
			'xStr = xStr & "," & clng(Request("hidselTaisyoCd"))
			xStr = xStr & "," & clng(Request("hidTenpoCd"))
		case 2
			xStr = xStr & ",0 "
			xStr = xStr & ",0 "
	end select
	xStr = xStr & ",'" & apstrFromDate & "'"
	xStr = xStr & ",'" & apstrToDate & "'"
	xStr = xStr & "," & clng(Request("hidSikibetuCd"))
	xStr = xStr & ",'" & Request("hidTirasiNm") & "'"
	xStr = xStr & ",0"										'ﾁﾗｼ区分固定
	xStr = xStr & ",'" & Request("hidrdoHaihuKbn") & "'"		'配布区分
	xStr = xStr & ",'" & apintOrderby & "'"					'表示優先順位
	xStr = xStr & ",'" & agstrUserID & "'"
	xStr = xStr & ",'" & agstrDateTime & "')"

	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		call cfCloseDatabase
		exit function
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

'	for xIdx = 0 to Ubound(apstrselTaisyoCd)
'		xStr = "insert into M_販促ﾁﾗｼ ("
'		xStr = xStr & "  企業CD "
'		xStr = xStr & ", 業態CD "
'		xStr = xStr & ", 店舗CD "
'		xStr = xStr & ", 販促開始 "
'		xStr = xStr & ", 販促終了 "
'		xStr = xStr & ", ﾁﾗｼ識別番号 "
'		xStr = xStr & ", ﾁﾗｼ名称 "
'		xStr = xStr & ", ﾁﾗｼ区分 "
'		xStr = xStr & ", ﾕｰｻﾞID "
'		xStr = xStr & ", 更新日付) "
'		xStr = xStr & " values ( "
'		xStr = xStr & aglngKigyoCd
'		select case request("hidSetteiTaisyo")
'			case 0
'				xStr = xStr & "," & apstrselTaisyoCd(xIdx)
'				xStr = xStr & ",0 "
'			case 1	
'				xStr = xStr & ",0 "
'				xStr = xStr & "," & apstrselTaisyoCd(xIdx)
'			case 2
'				xStr = xStr & ",0 "
'				xStr = xStr & ",0 "
'		end select
'		xStr = xStr & ",'" & apstrFromDate & "'"
'		xStr = xStr & ",'" & apstrToDate & "'"
'		xStr = xStr & "," & request("hidSikibetuCd")
'		xStr = xStr & ",'" & request("hidTirasiNm") & "'"
'		xStr = xStr & "," & request("hidrdoHaihuKbn")
'		xStr = xStr & ",'" & agstrUserID & "'"
'		xStr = xStr & ",'" & agstrDateTime & "')"	
'		objConn.execute xStr,xCnt
'		if err<>0 then
'			Call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			objConn.RollbackTrans
'			call asDisplayMsg(99,0)
'			call cfCloseDatabase
'			exit function
'		else
'			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'		end if
'	next
	
	'ｷｬﾝﾍﾟｰﾝ商品設定登録
	if Trim(request("hidKyanpenTourokuFlg"))="1" then
		'WKﾃﾞｰﾀ分削除
		xStr = "delete from M_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where exists ( select  * from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where WM_ｷｬﾝﾍﾟｰﾝ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD=M_ｷｬﾝﾍﾟｰﾝ.店舗CD "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.販促区分=M_ｷｬﾝﾍﾟｰﾝ.販促区分 "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.設定CD1=M_ｷｬﾝﾍﾟｰﾝ.設定CD1 "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.設定CD2=M_ｷｬﾝﾍﾟｰﾝ.設定CD2 "
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID=" & agstrSessionID
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.作成日時='" & agstrWKDateTime & "') "

		objConn.execute xStr,xCnt
								
		if err<>0 then
			Call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
			objConn.RollbackTrans
			call asDisplayMsg(99,0)
			call cfCloseDatabase
			exit function
		else
			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		'WKﾃﾞｰﾀ挿入
		xStr = "insert into M_ｷｬﾝﾍﾟｰﾝ ("
		xStr = xStr & "企業CD " 
		xStr = xStr & ",業態CD "
		xStr = xStr & ",店舗CD "
		xStr = xStr & ",ﾁﾗｼ識別番号 "
		xStr = xStr & ",販促区分 "
		xStr = xStr & ",ﾒﾆｭｰCD "
		xStr = xStr & ",ﾒﾆｭｰ名称 "
		xStr = xStr & ",設定CD1 "
		xStr = xStr & ",設定CD2 "
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",通常ﾒﾆｭｰ表示区分 "
		xStr = xStr & ",ﾕｰｻﾞID "
		xStr = xStr & ",更新日付) "
		xStr = xStr & " select " & aglngKigyoCd
		xStr = xStr & ",業態CD "
		xStr = xStr & ",店舗CD "
		xStr = xStr & "," & clng(Request("hidSikibetuCd"))
		xStr = xStr & ",販促区分 " 
		xStr = xStr & ",ﾒﾆｭｰCD " 
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 " 
		xStr = xStr & ",設定CD1 "
		xStr = xStr & ",設定CD2 "
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",通常ﾒﾆｭｰ表示区分 " 
		xStr = xStr & ",'" & agstrUserID & "'"
		xStr = xStr & ",'" & agstrDateTime & "'"
		xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where 企業CD=" & aglngKigyoCd
		xStr = xStr & " and SESSIONID='" & agstrSessionID & "'"
		xStr = xStr & " and 作成日時='" & agstrWKDateTime & "'"
		xStr = xStr & " and ｷｬﾝﾍﾟｰﾝ価格 is not null "
	
		objConn.execute xStr,xCnt
								
		if err<>0 then
			Call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
			objConn.RollbackTrans
			call asDisplayMsg(99,0)
			call cfCloseDatabase
			exit function
		else
			Call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
		end if		
	end if
		
	call asDisplayMsg(6,0)
	
    objConn.CommitTrans
	
	call cfCloseDatabase
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%
	'データベース接続解除
	call cfCloseDatabase
	
	afUpdate=true
	
End function
%>



<%
Sub asDelete()
'************************************************************************
'*  関数名　　: Sub asDelete() 
'*  版数　　　: 001
'*  機能概要　: データ削除処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応  by 土井
'************************************************************************
Dim xStr
Dim xCnt
on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99,0)
		exit sub
	end if
	
	objConn.BeginTrans
	
	'販促チラシ削除
	xStr = "delete from M_販促ﾁﾗｼ where 企業CD=" & aglngKigyoCd & " and ﾁﾗｼ識別番号=" & request("hidSikibetuCd")
	xStr = xStr & " AND 業態CD=" & Trim(clng(Request("hidGyotaiCd"))) & " AND 店舗CD=" & Trim(clng(Request("hidTenpoCd")))	'Rev 9.6.25
	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"asDelete(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit sub
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'キャンペーン商品設定削除
	xStr = "delete from M_ｷｬﾝﾍﾟｰﾝ where 企業CD=" & aglngKigyoCd & " and ﾁﾗｼ識別番号=" & request("hidSikibetuCd")
	select case request("hidSetteiTaisyo")
	case 0,1
		xStr = xStr & " AND 業態CD=" & Trim(clng(Request("hidGyotaiCd"))) & " AND 店舗CD=" & Trim(clng(Request("hidTenpoCd")))	'Rev 9.6.25
	end select
	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"asDelete(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit sub
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'クーポン削除
	xStr = "delete from M_ｸｰﾎﾟﾝ where 企業CD=" & aglngKigyoCd & " and ﾁﾗｼ識別番号=" & request("hidSikibetuCd")
	select case request("hidSetteiTaisyo")
	case 0,1
		xStr = xStr & " AND 業態CD=" & Trim(clng(Request("hidGyotaiCd"))) & " AND 店舗CD=" & Trim(clng(Request("hidTenpoCd")))	'Rev 9.6.25
	end select
	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"asDelete(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit sub
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	objConn.CommitTrans

	call asDisplayMsg(5,0)

	'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asInsert()
'************************************************************************
'*  関数名　　: Sub asInsert() 
'*  版数　　　: 001
'*  機能概要　: データ登録処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2008/06/16 Rev 8.6.16 複写登録ﾊﾞｸﾞ修正,識別番号を自動採番から手入力に変更 by 大庭
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応(項目追加/複数登録なし) by 土井
'************************************************************************
Dim xStr
Dim xStrIns
Dim xCnt
Dim apstrselTaisyoCd
Dim apstrFromDate
Dim apstrToDate
Dim apintOrderby		'Rev 9.6.25 add
Dim xIdx
Dim xTo
Dim xMotoGyotai
Dim xTemp()
Dim xTempcnt

on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99,0)
		exit sub
	end if
	
	'対象期間セット
	apstrFromDate=request("txtYear_S") & "/" & right("0" & request("selMonth_S"),2) & "/" & right("0" & request("selDate_S"),2)
	if request("txtYear_E")<>"" then
		apstrToDate=request("txtYear_E") & "/" & right("0" & request("selMonth_E"),2) & "/" & right("0" & request("selDate_E"),2)
	else
		apstrToDate="9999/99/99"
	end if
	
	'Rev 9.6.25 
	if Request("hidOrderby")<>"" then
		apintOrderby = 	clng(Request("hidOrderby"))
	else
		apintOrderby = 9999
	end if
	
	'データ重複チェック
	xStr ="select ﾁﾗｼ識別番号 from M_販促ﾁﾗｼ where 企業CD = " & aglngKigyoCd
	xStr = xStr & " and ﾁﾗｼ識別番号 = " & Request("hidSikibetuCd")
	select case request("hidSetteiTaisyo")
	case 0	'業態
		xStr = xStr & " and (業態CD=0 or (業態CD=" & clng(Request("hidselTaisyoCd")) & " and 店舗CD=0))"
	case 1	'店舗
		xStr = xStr & " and (店舗CD=0 or (業態CD=0 and 店舗CD=" & clng(Request("hidselTaisyoCd")) & "))"
	case 2	'全店
	end select
	select case cfMkArraySearchData(xStr,xTempcnt,xTemp,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		call asDisplayMsg(99,0)
		exit sub	
	case SQL_DATA_NONE	
	case SQL_SUCCESS
		call asDisplayMsg(11,0)
		exit sub	
	end select

	objConn.BeginTrans

  'Rev 9.6.25 設定対象単一選択による変更 Start
	'** 販促チラシ登録
	xStr = "INSERT INTO M_販促ﾁﾗｼ ("
	xStr = xStr & "  企業CD "
	xStr = xStr & ", 業態CD "
	xStr = xStr & ", 店舗CD "
	xStr = xStr & ", 販促開始 "
	xStr = xStr & ", 販促終了 "
	xStr = xStr & ", ﾁﾗｼ識別番号 "
	xStr = xStr & ", ﾁﾗｼ名称 "
	xStr = xStr & ", ﾁﾗｼ区分 "
	xStr = xStr & ", 配布区分 "
	xStr = xStr & ", 表示優先順位 "
	xStr = xStr & ", ﾕｰｻﾞID "
	xStr = xStr & ", 更新日付) "
	xStr = xStr & " values ( "
	xStr = xStr & aglngKigyoCd
	select case request("hidSetteiTaisyo")
		case 0
			xStr = xStr & "," & clng(Request("hidselTaisyoCd"))
			xStr = xStr & ",0 "
		case 1	
			xStr = xStr & ",0 "
			xStr = xStr & "," & clng(Request("hidselTaisyoCd"))
		case 2
			xStr = xStr & ",0 "
			xStr = xStr & ",0 "
	end select
	xStr = xStr & ",'" & apstrFromDate & "'"
	xStr = xStr & ",'" & apstrToDate & "'"
	xStr = xStr & "," & clng(Request("hidSikibetuCd"))
	xStr = xStr & ",'" & Request("hidTirasiNm") & "'"
	xStr = xStr & ",0"										'ﾁﾗｼ区分固定
	xStr = xStr & ",'" & Request("hidrdoHaihuKbn") & "'"		'配布区分
	xStr = xStr & ",'" & apintOrderby & "'"					'表示優先順位
	xStr = xStr & ",'" & agstrUserID & "'"
	xStr = xStr & ",'" & agstrDateTime & "')"

	objConn.execute xStr,xCnt
	if err<>0 then
		call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit sub
	else
		call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
'	if trim(request("hidSetteiTaisyo")) = "2" then
'		xTo = 0
'	else
'		xTo = Ubound(apstrselTaisyoCd)
'	end if
'	for xIdx = 0 to xTo
'		xStr = "insert into M_販促ﾁﾗｼ ("
'		xStr = xStr & "  企業CD "
'		xStr = xStr & ", 業態CD "
'		xStr = xStr & ", 店舗CD "
'		xStr = xStr & ", 販促開始 "
'		xStr = xStr & ", 販促終了 "
'		xStr = xStr & ", ﾁﾗｼ識別番号 "
'		xStr = xStr & ", ﾁﾗｼ名称 "
'		xStr = xStr & ", ﾁﾗｼ区分 "
'		xStr = xStr & ", ﾕｰｻﾞID "
'		xStr = xStr & ", 更新日付) "
'		xStr = xStr & " values ( "
'		xStr = xStr & aglngKigyoCd
'		select case request("hidSetteiTaisyo")
'			case 0
'				xStr = xStr & "," & apstrselTaisyoCd(xIdx)
'				xStr = xStr & ",0 "
'			case 1	
'				xStr = xStr & ",0 "
'				xStr = xStr & "," & apstrselTaisyoCd(xIdx)
'			case 2
'				xStr = xStr & ",0 "
'				xStr = xStr & ",0 "
'		end select
'		xStr = xStr & ",'" & apstrFromDate & "'"
'		xStr = xStr & ",'" & apstrToDate & "'"
'		xStr = xStr & "," & agstrSaisin
'		xStr = xStr & ",'" & request("hidTirasiNm") & "'"
'		xStr = xStr & "," & request("hidrdoTirasiKbn")
'		xStr = xStr & ",'" & agstrUserID & "'"
'		xStr = xStr & ",'" & agstrDateTime & "')"	
'		objConn.execute xStr,xCnt
'		if err<>0 then
'			Call csOutputLogTxt(Err.Number,"afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
'			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			objConn.RollbackTrans
'			call asDisplayMsg(99,0)
'			exit sub
'		else
'			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'		end if
'	next
	

	'ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ登録
	if Trim(request("hidKyanpenTourokuFlg"))="1" then	
		'insert句
		xStrIns = "insert into M_ｷｬﾝﾍﾟｰﾝ ("
		xStrIns = xStrIns & "企業CD " 
		xStrIns = xStrIns & ",業態CD "
		xStrIns = xStrIns & ",店舗CD "
		xStrIns = xStrIns & ",ﾁﾗｼ識別番号 "
		xStrIns = xStrIns & ",販促区分 "
		xStrIns = xStrIns & ",ﾒﾆｭｰCD "
		xStrIns = xStrIns & ",ﾒﾆｭｰ名称 "
		xStrIns = xStrIns & ",設定CD1 "
		xStrIns = xStrIns & ",設定CD2 "
		xStrIns = xStrIns & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStrIns = xStrIns & ",通常ﾒﾆｭｰ表示区分 "
		xStrIns = xStrIns & ",ﾕｰｻﾞID "
		xStrIns = xStrIns & ",更新日付) "
		xStr = xStrIns
		xStr = xStr & " select " & aglngKigyoCd
		xStr = xStr & ",業態CD "
		xStr = xStr & ",店舗CD "
		xStr = xStr & "," & clng(Request("hidSikibetuCd"))
		xStr = xStr & ",販促区分 " 
		xStr = xStr & ",ﾒﾆｭｰCD " 
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 " 
		xStr = xStr & ",設定CD1 "
		xStr = xStr & ",設定CD2 "
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",通常ﾒﾆｭｰ表示区分 " 
		xStr = xStr & ",'" & agstrUserID & "'"
		xStr = xStr & ",'" & agstrDateTime & "'"
		xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where 企業CD=" & aglngKigyoCd
		xStr = xStr & " and SESSIONID='" & agstrSessionID & "'"
		xStr = xStr & " and 作成日時='" & agstrWKDateTime & "'"
		xStr = xStr & " and ｷｬﾝﾍﾟｰﾝ価格 is not null "
				
		objConn.execute xStr,xCnt
		if err<>0 then
			Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
			objConn.RollbackTrans
			call asDisplayMsg(99,0)
			exit sub
		else
			CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if	
		
	end if

	'Rev 9.6.25 この処理に入ることはない↓↓
	if cint(agintFukusyaFlg)=1 then

		select case trim(request("hidSetteiTaisyo"))
		
		case "0"
		'業態に複写時
			
			xStr = xStrIns
			xStr = xStr & " select 企業CD "
			xStr = xStr & ",業態CD "
			xStr = xStr & ",店舗CD "
			xStr = xStr & "," & agstrSaisin
			xStr = xStr & ",ﾒﾆｭｰCD " 
			xStr = xStr & ",設定CD1 "
			xStr = xStr & ",設定CD2 "
			xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
			xStr = xStr & ",'" & agstrUserID & "'"
			xStr = xStr & ",'" & agstrDateTime & "'"
			xStr = xStr & " from M_ｷｬﾝﾍﾟｰﾝ "
			xStr = xStr & " where 企業CD=" & aglngKigyoCd
			xStr = xStr & " and ﾁﾗｼ識別番号=" & request("hidFukusyaTirasiCd")
			xStr = xStr & " and ((業態CD=0 and 店舗CD in (select 店舗CD from M_店舗 where 企業CD=" & aglngKigyoCd & " and 業態CD in (" & request("hidselTaisyoCd") & ")))"
			xStr = xStr & "   or (店舗CD=0 and 業態CD in (" & request("hidselTaisyoCd") & ")))"
						
			objConn.execute xStr,xCnt
			if err<>0 then
				Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
				objConn.RollbackTrans
				call asDisplayMsg(99,0)
				exit sub
			else
				CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			if xCnt = 0 then
				call asDisplayMsg(4,5)
				objConn.CommitTrans
				'データベース接続解除
				call cfCloseDatabase
			end if
	
		case "2"
		'全店に複写時→無条件
			xStr = xStrIns
			xStr = xStr & " select 企業CD "
			xStr = xStr & ",業態CD "
			xStr = xStr & ",店舗CD "
			xStr = xStr & "," & agstrSaisin
			xStr = xStr & ",ﾒﾆｭｰCD " 
			xStr = xStr & ",設定CD1 "
			xStr = xStr & ",設定CD2 "
			xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
			xStr = xStr & ",'" & agstrUserID & "'"
			xStr = xStr & ",'" & agstrDateTime & "'"
			xStr = xStr & " from M_ｷｬﾝﾍﾟｰﾝ "
			xStr = xStr & " where 企業CD=" & aglngKigyoCd
			xStr = xStr & " and ﾁﾗｼ識別番号=" & request("hidFukusyaTirasiCd")
					
			objConn.execute xStr,xCnt
			if err<>0 then
				Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
				objConn.RollbackTrans
				call asDisplayMsg(99,0)
				exit sub
			else
				CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			if xCnt = 0 then
				call asDisplayMsg(4,5)
				objConn.CommitTrans
				'データベース接続解除
				call cfCloseDatabase
			end if			
		
		case "1"
		'店舗に複写時･･･複写先店舗単位でﾃﾞｰﾀ作成
			for xIdx = 0 to Ubound(apstrselTaisyoCd)
				xStr = xStrIns
				'元ﾁﾗｼの店舗CDが一致するﾃﾞｰﾀ（ある場合優先）
				xStr = xStr & "select M_ｷｬﾝﾍﾟｰﾝ.企業CD"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.業態CD"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.店舗CD"
				xStr = xStr & "," & agstrSaisin
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.設定CD1"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.設定CD2"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格"
				xStr = xStr & ",'" & agstrUserID & "'"
				xStr = xStr & ",'" & agstrDateTime & "' "
				xStr = xStr & "from M_ｷｬﾝﾍﾟｰﾝ "
				xStr = xStr & "where M_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd
				xStr = xStr & "  and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=" & apstrselTaisyoCd(xIdx)
				xStr = xStr & "  and M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=" & request("hidFukusyaTirasiCd")
				xStr = xStr & " union "
				'元ﾁﾗｼの業態CDが一致するﾃﾞｰﾀ（店舗ﾃﾞｰﾀがない場合に店舗ﾃﾞｰﾀに書き換えて使用）
				xStr = xStr & " select M_ｷｬﾝﾍﾟｰﾝ.企業CD"
				xStr = xStr & ",0," & apstrselTaisyoCd(xIdx) 
				xStr = xStr & "," & agstrSaisin
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.設定CD1"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.設定CD2"
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格"
				xStr = xStr & ",'" & agstrUserID & "'"
				xStr = xStr & ",'" & agstrDateTime & "' "
				xStr = xStr & "from M_ｷｬﾝﾍﾟｰﾝ "
				xStr = xStr & "left join "
				xStr = xStr & " (select distinct * from M_ｷｬﾝﾍﾟｰﾝ"
				xStr = xStr & "    where 企業CD=" & aglngKigyoCd
				xStr = xStr & "      and 店舗CD=" & apstrselTaisyoCd(xIdx)
				xStr = xStr & "      and ﾁﾗｼ識別番号=" & request("hidFukusyaTirasiCd") & ") as M_店舗ｷｬﾝﾍﾟｰﾝ"
				xStr = xStr & "  on M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=M_店舗ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "

				xStr = xStr & "where M_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd
				xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=(select 業態CD from M_店舗 where 企業CD=" & aglngKigyoCd & " and 店舗CD=" & apstrselTaisyoCd(xIdx) & ")"
				xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=" & request("hidFukusyaTirasiCd")
				xStr = xStr & " and M_店舗ｷｬﾝﾍﾟｰﾝ.企業CD is null"			

				objConn.execute xStr,xCnt
				if err<>0 then
					Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
					objConn.RollbackTrans
					call asDisplayMsg(99,0)
					exit sub
				else
					CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			next
			
		end select
	end if

	call asDisplayMsg(4,4)
	
	objConn.CommitTrans

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>


<%
Sub asDisplayMsg(apintMsgCd,apintMsgCd2)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Rev 001 版数を001とする  by 山村
'*  更新履歴　: 2008/06/16 Rev 8.6.16 識別番号を自動採番から手入力に変更 by 大庭
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "識別番号 = " & aglngSikibetuCd & "番は、他のユーザにより"
	case 8
		apstrMsg = "業態マスタに必要なデータがありませんでした"
	case 9
		apstrMsg = "店舗マスタに必要なデータがありませんでした"
	case 10
		apstrMsg = "業態マスタまたは店舗マスタに必要なデータがありませんでした"
	case 11
		apstrMsg = "識別番号 = " & aglngSikibetuCd & "番は既に登録されています。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	select case apintMsgCd2
	case 0
		apstrMsg2 =""
	case 4
		apstrMsg2 ="識別番号 = 「" & request("hidSikibetuCd") & "」番"
	case 5
		apstrMsg2 ="識別番号 = 「" & request("hidSikibetuCd") & "」番<br>（ｷｬﾝﾍﾟｰﾝ商品は複写されていません）"	
	case 7
		apstrMsg2 ="データが削除されています"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%><br><br><%=apstrMsg2%></strong></font>
				</center>
				
		<% if apintMsgCd = 11 then	'元の画面に戻る用フォーム（データ重複時のみ）%>
		
			<% if cint(agintSeniPhase)<>1 and cint(agintSeniPhase)<>3 then	%>
				<form action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">	
				<input type="hidden" name="hidPhase" value="3">
			<% else	%>
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">	
				<input type="hidden" name="hidPhase" value="11">
			<% end if	%>
						
				<input type="hidden" name="hidSikibetuCd" value="<% = Request("hidSikibetuCd") %>">
				<input type="hidden" name="hidTirasiNm" value="<% =Request("hidTirasiNm") %>">
				<input type="hidden" name="txtYear_S" value="<% = request("txtYear_S") %>">
				<input type="hidden" name="selMonth_S" value="<% = request("selMonth_S") %>">
				<input type="hidden" name="selDate_S" value="<% = request("selDate_S") %>">
				<input type="hidden" name="txtYear_E" value="<% = request("txtYear_E") %>">
				<input type="hidden" name="selMonth_E" value="<% = request("selMonth_E") %>">
				<input type="hidden" name="selDate_E" value="<% = request("selDate_E") %>">
				<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>">
				<input type="hidden" name="hidselTaisyoNm" value="<% = request("hidselTaisyoNm")%> ">
				<input type="hidden" name="hidselTaisyoCd" value="<% = request("hidselTaisyoCd")%> ">
				<input type="hidden" name="hidSetteiTaisyo" value="<% = request("hidSetteiTaisyo")%> ">
				<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=request("hidCancelselTaisyoGyotaiCd")%>">
				<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=request("hidCancelselTaisyoGyotaiNm")%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=request("hidCancelselTaisyoTenpoCd")%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=request("hidCancelselTaisyoTenpoNm")%>">
				<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
				<input type="hidden" name="hidSyokiselTaisyo" value="<%=request("hidSyokiselTaisyo")%>">
				<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=request("hidSyokiSetteiTaisyo")%>">
				<input type="hidden" name="hidSyokiselKbn" value="<%=request("hidSyokiselKbn")%>">
				<input type="hidden" name="hidSyokiYear_S" value="<%=request("hidSyokiYear_S")%>">
				<input type="hidden" name="hidSyokiMonth_S" value="<%=request("hidSyokiMonth_S")%>">
				<input type="hidden" name="hidSyokiDate_S" value="<%=request("hidSyokiDate_S")%>">
				<input type="hidden" name="hidSyokiYear_E" value="<%=request("hidSyokiYear_E")%>">
				<input type="hidden" name="hidSyokiMonth_E" value="<%=request("hidSyokiMonth_E")%>">
				<input type="hidden" name="hidSyokiDate_E" value="<%=request("hidSyokiDate_E")%>">
				<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=request("hidSyokiTaisyoKbn")%>">
				<input type="hidden" name="hidSyokiTirasiNm" value="<%=request("hidSyokiTirasiNm")%>">
				<input type="hidden" name="hidFukusyaFlg" value="<%=request("hidFukusyaFlg")%>">
				<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
				<input type="hidden" name="hidDateTime" value="<% = request("hidDateTime")%>">	
				<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
				<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
				<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=Request("hidKyanpenKaiheiFlg")%>">
				<input type="hidden" name="hidrdoHaihuKbn" value="<% = Request("hidrdoHaihuKbn") %>">
				<input type="hidden" name="hidOrderby" value="<% = Request("hidOrderby") %>">
				
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1></form></center></td></tr>
			</td></tr>
		<% end if	%>
				
				
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

