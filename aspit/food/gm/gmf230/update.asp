<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 表画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agstrPhase				'フェイズ
Dim agintError				'エラーCD
Dim agstrHKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrChikuTbl()			'地区表示用配列
Dim agstrShiireTbl()		'仕入先表示用配列
Dim agstrSyokuzaiTbl()		'業者食材表示用配列
Dim agstrDefChikuCd			'初期表示地区CD
Dim agstrDefChikuNm			'初期表示地区名
Dim agstrDefShiireCd		'初期表示仕入先CD(旧)
Dim agstrDefSyokuzaiCd		'初期表示食材CD(旧)
Dim agstrDefSyokuzaiNm		'初期表示食材名(旧)
Dim agstrDefHonbuTanka		'初期表示本部単価(旧)
Dim agstrDefNewHonbuTanka	'初期表示新本部単価(旧)
Dim agstrDefTenpoTanka		'初期表示店舗単価(旧)
Dim agstrDefNewTenpoTanka	'初期表示新店舗単価(旧)
Dim agstrDefDate			'初期表示新単価開始日(旧)
Dim agstrDefShiireCd_New	'初期表示仕入先CD(新)
Dim agstrDefSyokuzaiCd_New	'初期表示食材CD(新)
Dim agstrDefSyokuzaiNm_New	'初期表示食材名(新)
Dim agstrDefHonbuTanka_New	'初期表示本部単価(新)
Dim agstrDefNewHonbuTanka_New'初期表示新本部単価(新)
Dim agstrDefTenpoTanka_New	'初期表示店舗単価(新)
Dim agstrDefNewTenpoTanka_New'初期表示新店舗単価(新)
Dim agstrDefDate_New		'初期表示新単価開始日(新)
Dim agstrDefKaishibi		'初期表示新仕入先開始日
Dim agstrSyuseiNo			'修正行
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrHKigyoCd = Request("hidKigyoCd")				'引継ぎ企業CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")			'引継ぎ食材CD
	agintError = 0										'エラーコード(初期化)
	agstrPhase = Request("hidPhase")
		
	select case agstrPhase
	case "1"
	'修正
		agstrDefChikuCd			= Request("hidChikuCd")					'初期表示地区CD
		agstrDefShiireCd		= Request("hidKShiireCd")				'初期表示仕入先CD(旧)
		agstrDefSyokuzaiCd		= Request("hidKSyokuzaiCd")				'初期表示食材CD(旧)
		agstrDefSyokuzaiNm		= Request("hidKSyokuzaiNm")				'初期表示食材名(旧)
		agstrDefShiireCd_New	= Request("hidNShiireCd")				'初期表示仕入先CD(新)
		if cstr(agstrDefShiireCd_New) = "0" or cstr(agstrDefShiireCd_New) = "" then
			agstrDefShiireCd_New	= 0
			agstrDefSyokuzaiCd_New	= 0									'初期表示食材CD(新)
			agstrDefSyokuzaiNm_New	= ""								'初期表示食材名(新)
			agstrDefKaishibi		= ""								'初期表示新仕入先開始日
		else
			agstrDefSyokuzaiCd_New	= Request("hidNSyokuzaiCd")			'初期表示食材CD(新)
			agstrDefSyokuzaiNm_New	= Request("hidNSyokuzaiNm")			'初期表示食材名(新)
			agstrDefKaishibi		= Request("hidDate")				'初期表示新仕入先開始日
		end if
		agstrSyuseiNo			= Request("hidNo")						'修正行
		'初期表示食材データ取得
		if afSyokuzaiGetData = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
	case "2"
	'更新前チェック
		if cstr(Request("hidChikuCd_before")) <> cstr(Request("hidChikuCd")) then
			'データ重複チェック
			if afChkData = false then 
				if agintError <> 0 then
					'エラー
					call asErrorHTML
					exit sub
				end if
				exit sub
			end if
		end if
		agstrSyuseiNo				= Request("hidGyoNo")	'修正行
		agstrDefChikuCd				= 0		'初期表示地区CD
		agstrDefShiireCd			= 0		'初期表示仕入先CD(旧)
		agstrDefSyokuzaiCd			= 0		'初期表示食材CD(旧)
		agstrDefSyokuzaiNm			= ""	'初期表示食材名(旧)
		agstrDefShiireCd_New		= 0		'初期表示仕入先CD(新)
		agstrDefSyokuzaiCd_New		= 0		'初期表示食材CD(新)
		agstrDefShiireCd_New		= 0		'初期表示仕入先CD(新)
		agstrDefKaishibi			= ""	'初期表示新仕入先開始日
		agstrDefHonbuTanka			= 0		'初期表示本部単価(旧)
		agstrDefNewHonbuTanka		= 0		'初期表示新本部単価(旧)
		agstrDefTenpoTanka			= 0		'初期表示店舗単価(旧)
		agstrDefNewTenpoTanka		= 0		'初期表示新店舗単価(旧)
		agstrDefDate				= ""	'初期表示新単価開始日(旧)
		agstrDefHonbuTanka_New		= 0		'初期表示本部単価(新)
		agstrDefNewHonbuTanka_New	= 0		'初期表示新本部単価(新)
		agstrDefTenpoTanka_New		= 0		'初期表示店舗単価(新)
		agstrDefNewTenpoTanka_New	= 0		'初期表示新店舗単価(新)
		agstrDefDate_New			= ""	'初期表示新単価開始日(新)
	case else
	'新規登録時(初期表示)
		agstrDefChikuCd				= 0		'初期表示地区CD
		agstrDefShiireCd			= 0		'初期表示仕入先CD(旧)
		agstrDefSyokuzaiCd			= 0		'初期表示食材CD(旧)
		agstrDefSyokuzaiNm			= ""	'初期表示食材名(旧)
		agstrDefShiireCd_New		= 0		'初期表示仕入先CD(新)
		agstrDefSyokuzaiCd_New		= 0		'初期表示食材CD(新)
		agstrDefShiireCd_New		= 0		'初期表示仕入先CD(新)
		agstrDefKaishibi			= ""	'初期表示新仕入先開始日
		agstrDefHonbuTanka			= 0		'初期表示本部単価(旧)
		agstrDefNewHonbuTanka		= 0		'初期表示新本部単価(旧)
		agstrDefTenpoTanka			= 0		'初期表示店舗単価(旧)
		agstrDefNewTenpoTanka		= 0		'初期表示新店舗単価(旧)
		agstrDefDate				= ""	'初期表示新単価開始日(旧)
		agstrDefHonbuTanka_New		= 0		'初期表示本部単価(新)
		agstrDefNewHonbuTanka_New	= 0		'初期表示新本部単価(新)
		agstrDefTenpoTanka_New		= 0		'初期表示店舗単価(新)
		agstrDefNewTenpoTanka_New	= 0		'初期表示新店舗単価(新)
		agstrDefDate_New			= ""	'初期表示新単価開始日(新)
		agstrSyuseiNo				= 9999	'修正行
	end select
	'表示データ取得
	if afGetData = false then 
		if agintError <> 0 then
			'エラー
			call asErrorHTML
			exit sub
		end if
		exit sub
	end if
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetData = false

	if agstrPhase = "1" then
		'M_地区からデータ取得
		xStr = "SELECT 地区名称 FROM M_地区 "
		xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 地区CD = " & agstrDefChikuCd
		select case cfGetSearchData(xStr,agstrDefChikuNm,true)	
		case SQL_DATA_NONE
			call asKoushinHTML(99,"")
			exit function
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	else
		'M_地区からデータ取得
		xStr = "SELECT 地区CD,地区名称 FROM M_地区 "
		xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " "
		xStr = xStr & "ORDER BY 地区CD"
		select case cfMkArraySearchData(xStr,xTemp,agstrChikuTbl,true)	
		case SQL_DATA_NONE
			call asKoushinHTML(99,"")
			exit function
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	end if
	
	'M_企業仕入先からデータ取得
	xStr = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先 "
	xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " "
	xStr = xStr & "ORDER BY 仕入先CD"
	select case cfMkArraySearchData(xStr,xTemp,agstrShiireTbl,true)	
	case SQL_DATA_NONE
		call asKoushinHTML(99,"")
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	afGetData = true
End function
%>

<%
function afSyokuzaiGetData()
'************************************************************************
'*  関数名　　: function afSyokuzaiGetData() 
'*  版数　　　: 001
'*  機能概要　: 初期表示食材データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrTempTbl()

	afSyokuzaiGetData = false

	'M_業者企業食材からデータ取得
	xStr = "SELECT 本部旧売価,本部新売価,店舗旧売価,店舗新売価,新単価開始日 FROM M_業者企業食材 "
	xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 業者CD = " & agstrDefShiireCd & " "
	xStr = xStr & "AND 業者食材CD = '" & agstrDefSyokuzaiCd & "'"
	select case  cfMkArraySearchData(xStr,xTemp,apstrTempTbl,true)		
	case SQL_DATA_NONE
		call asKoushinHTML(99,"")
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	agstrDefHonbuTanka		= apstrTempTbl(0,0)		'初期表示本部単価(旧)
	agstrDefNewHonbuTanka	= apstrTempTbl(1,0)		'初期表示新本部単価(旧)
	agstrDefTenpoTanka		= apstrTempTbl(2,0)		'初期表示店舗単価(旧)
	agstrDefNewTenpoTanka	= apstrTempTbl(3,0)		'初期表示新店舗単価(旧)
	agstrDefDate			= apstrTempTbl(4,0)		'初期表示新単価開始日(旧)
	
	if cstr(agstrDefSyokuzaiCd_New) <> "0" then
	'M_業者企業食材からデータ取得
		xStr = "SELECT 本部旧売価,本部新売価,店舗旧売価,店舗新売価,新単価開始日 FROM M_業者企業食材 "
		xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 業者CD = " & agstrDefShiireCd_New & " "
		xStr = xStr & "AND 業者食材CD = '" & agstrDefSyokuzaiCd_New & "'"
		select case  cfMkArraySearchData(xStr,xTemp,apstrTempTbl,true)		
		case SQL_DATA_NONE
			call asKoushinHTML(99,"")
			exit function
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
		agstrDefHonbuTanka_New		= apstrTempTbl(0,0)		'初期表示本部単価(新)
		agstrDefNewHonbuTanka_New	= apstrTempTbl(1,0)		'初期表示新本部単価(新)
		agstrDefTenpoTanka_New		= apstrTempTbl(2,0)		'初期表示店舗単価(新)
		agstrDefNewTenpoTanka_New	= apstrTempTbl(3,0)		'初期表示新店舗単価(新)
		agstrDefDate_New			= apstrTempTbl(4,0)		'初期表示新単価開始日(新)
	else
		agstrDefHonbuTanka_New		= 0						'初期表示本部単価(新)
		agstrDefNewHonbuTanka_New	= 0						'初期表示新本部単価(新)
		agstrDefTenpoTanka_New		= 0						'初期表示店舗単価(新)
		agstrDefNewTenpoTanka_New	= 0						'初期表示新店舗単価(新)
		agstrDefDate_New			= 0						'初期表示新単価開始日(新)
	end if

	afSyokuzaiGetData = true
End function
%>

<%
function afChkData()
'************************************************************************
'*  関数名　　: function afChkData() 
'*  版数　　　: 001
'*  機能概要　: 重複データチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afChkData = false

	'M_食材地区単価をチェック
	xStr = "SELECT 企業CD FROM M_食材地区単価 "
	xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
	xStr = xStr & "AND 地区CD = " & Request("hidChikuCd")
	select case cfGetSearchData(xStr,xTemp,true)
	case SQL_SUCCESS
		call asKoushinHTML(1,"")
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	afChkData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html><head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<% if agstrPhase = "2" then%>
<script Language="JavaScript">
<!--
var xGyoNo_Koushin=<%= agstrSyuseiNo %>;
//明細修正or登録
function GyoSyuseiTouroku(){
	//データ修正済みフラグON
	parent.fraTitle.KakuninFlg = true;
	//更新ボタン押下可能
	parent.fraTable.CommandRedrawKoushinOK();
	if (xGyoNo_Koushin == 9999){
	//新規登録
		parent.fraTable.GyoTouroku('<%=Request("hidChikuNm")%>','<%=Request("hidShiireNm")%>','<%=Request("hidGSyokuzaiCd")%>',
		<%=Request("hidHonbu")%>,<%=Request("hidTenpo")%>,'<%=Request("hidTKaishi")%>',<%=Request("hidNHonbu")%>,
		<%=Request("hidNTenpo")%>,'<%=Request("hidKaishi")%>','<%=Request("hidShiireNm_N")%>','<%=Request("hidGSyokuzaiCd_N")%>',
		<%=Request("hidHonbu_N")%>,<%=Request("hidTenpo_N")%>,'<%=Request("hidTKaishi_N")%>',<%=Request("hidNHonbu_N")%>,
		<%=Request("hidNTenpo_N")%>,<%=Request("hidChikuCd")%>,<%=Request("hidShiireCd")%>,<%=Request("hidShiireCd_N")%>,
		'<%=Request("hidGSyokuzaiNm")%>','<%=Request("hidGSyokuzaiNm_N")%>');
		return;}
		
	if (xGyoNo_Koushin >= 100){
	//新規登録分の修正
		parent.fraTable.GyoTourokuSyusei(<%=agstrSyuseiNo%>,'<%=Request("hidChikuNm")%>','<%=Request("hidShiireNm")%>','<%=Request("hidGSyokuzaiCd")%>',
		<%=Request("hidHonbu")%>,<%=Request("hidTenpo")%>,'<%=Request("hidTKaishi")%>',<%=Request("hidNHonbu")%>,
		<%=Request("hidNTenpo")%>,'<%=Request("hidKaishi")%>','<%=Request("hidShiireNm_N")%>','<%=Request("hidGSyokuzaiCd_N")%>',
		<%=Request("hidHonbu_N")%>,<%=Request("hidTenpo_N")%>,'<%=Request("hidTKaishi_N")%>',<%=Request("hidNHonbu_N")%>,
		<%=Request("hidNTenpo_N")%>,<%=Request("hidChikuCd")%>,<%=Request("hidShiireCd")%>,<%=Request("hidShiireCd_N")%>,
		'<%=Request("hidGSyokuzaiNm")%>','<%=Request("hidGSyokuzaiNm_N")%>');
		return;}
			
	//修正
	if (parent.fraTable.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value == 2){
	//指定行を削除行（灰色）から元に戻す
		parent.fraTable.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value = 0;
		parent.fraTable.trGyo<%= agstrSyuseiNo %>.style.backgroundColor = "Moccasin";
		parent.fraTable.trGyoSec<%= agstrSyuseiNo %>.style.backgroundColor = "Moccasin";
	}	
	parent.fraTable.idChikuNm<%= agstrSyuseiNo %>.innerText = '<%=Request("hidChikuNm")%>';
	parent.fraTable.idShiireNm<%= agstrSyuseiNo %>.innerText = '<%=Request("hidShiireNm")%>';
	parent.fraTable.idSyokuzaiCd<%= agstrSyuseiNo %>.innerText = '<%=Request("hidGSyokuzaiCd")%>';
	parent.fraTable.idHonbu<%= agstrSyuseiNo %>.innerText = <%=Request("hidHonbu")%>;
	parent.fraTable.idTenpo<%= agstrSyuseiNo %>.innerText = <%=Request("hidTenpo")%>;
	<% if cstr(Request("hidTKaishi")) = "9999/99/99" then%>
	parent.fraTable.idTankaKaishibi<%= agstrSyuseiNo %>.innerText = '　'
	<%else%>
	parent.fraTable.idTankaKaishibi<%= agstrSyuseiNo %>.innerText = '<%=Request("hidTKaishi")%>';
	<%end if%>
	parent.fraTable.idNewHonbu<%= agstrSyuseiNo %>.innerText = <%=Request("hidNHonbu")%>;
	parent.fraTable.idNewTenpo<%= agstrSyuseiNo %>.innerText = <%=Request("hidNTenpo")%>;
	parent.fraTable.document.frmKoushin.hidChikuCd<%= agstrSyuseiNo %>.value = <%=Request("hidChikuCd")%>;
	parent.fraTable.document.frmKoushin.hidShiireCd<%= agstrSyuseiNo %>.value = <%=Request("hidShiireCd")%>;
	parent.fraTable.document.frmKoushin.hidGSyokuzaiCd<%= agstrSyuseiNo %>.value = '<%=Request("hidGSyokuzaiCd")%>';
	parent.fraTable.document.frmKoushin.hidGSyokuzaiNm<%= agstrSyuseiNo %>.value = '<%=Request("hidGSyokuzaiNm")%>';
	<%if Request("hidShiireCd_N") = "0" then%>
	parent.fraTable.idKaishibi<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idShiireNm_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idSyokuzaiCd_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idHonbu_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idTenpo_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idTankaKaishibi_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idNewHonbu_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.idNewTenpo_New<%= agstrSyuseiNo %>.innerText = '　';
	parent.fraTable.document.frmKoushin.hidShiireCd_New<%= agstrSyuseiNo %>.value = 0;
	parent.fraTable.document.frmKoushin.hidGSyokuzaiCd_New<%= agstrSyuseiNo %>.value = 0;
	parent.fraTable.document.frmKoushin.hidKaishibi<%= agstrSyuseiNo %>.value =  '';
	parent.fraTable.document.frmKoushin.hidGSyokuzaiNm_New<%= agstrSyuseiNo %>.value = '';
	<%else%>
	parent.fraTable.idKaishibi<%= agstrSyuseiNo %>.innerText = '<%=Request("hidKaishi")%>';
	parent.fraTable.idShiireNm_New<%= agstrSyuseiNo %>.innerText = '<%=Request("hidShiireNm_N")%>';
	parent.fraTable.idSyokuzaiCd_New<%= agstrSyuseiNo %>.innerText = '<%=Request("hidGSyokuzaiCd_N")%>';
	parent.fraTable.idHonbu_New<%= agstrSyuseiNo %>.innerText = <%=Request("hidHonbu_N")%>;
	parent.fraTable.idTenpo_New<%= agstrSyuseiNo %>.innerText = <%=Request("hidTenpo_N")%>;
	<% if cstr(Request("hidTKaishi_N")) = "9999/99/99" then%>
	parent.fraTable.idTankaKaishibi_New<%= agstrSyuseiNo %>.innerText = '　';
	<%else%>
	parent.fraTable.idTankaKaishibi_New<%= agstrSyuseiNo %>.innerText = '<%=Request("hidTKaishi_N")%>';
	<%end if%>
	parent.fraTable.idNewHonbu_New<%= agstrSyuseiNo %>.innerText = <%=Request("hidNHonbu_N")%>;
	parent.fraTable.idNewTenpo_New<%= agstrSyuseiNo %>.innerText = <%=Request("hidNTenpo_N")%>;
	parent.fraTable.document.frmKoushin.hidShiireCd_New<%= agstrSyuseiNo %>.value = '<%=Request("hidShiireCd_N")%>';
	parent.fraTable.document.frmKoushin.hidGSyokuzaiCd_New<%= agstrSyuseiNo %>.value = '<%=Request("hidGSyokuzaiCd_N")%>';
	parent.fraTable.document.frmKoushin.hidKaishibi<%= agstrSyuseiNo %>.value =  '<%=Request("hidKaishi")%>';
	parent.fraTable.document.frmKoushin.hidGSyokuzaiNm_New<%= agstrSyuseiNo %>.value = '<%=Request("hidGSyokuzaiNm_N")%>';
	<%end if%>
	
}
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}
-->
</script></head>
<body onload="csGetDayname();GyoSyuseiTouroku();" OnUnload="CloseWindow();">
<%agstrSyuseiNo	= 9999	'修正行
else%>
<script Language="JavaScript">
<!--
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}
-->
</script></head>
<body onload="csGetDayname();" OnUnload="CloseWindow();">
<%end if%>

<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<form action="update.asp" method="post" name="frmKoushin" target="fraUpdate"><!--データ更新フォーム-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="210px" height="20px" nowrap align="left">
	<font color="white">地区名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="210px" height="20px" nowrap align="left">
	<font color="white">仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="275px" height="20px" nowrap align="left">
	<font color="white">業者食材名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" height="20px" nowrap align="center" rowspan="2">
	<font color="white">更新</font></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">新仕入先開始日</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">新仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">新業者食材名</font></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<% if agstrPhase = "1" then		'修正%>
<% = cfSetSpace(agstrDefChikuNm) %></td>
<%else		'新規登録%>
	<select size="1" name="selChiku" style="WIDTH:205px">
		<option value="<%= agstrChikuTbl(0,0)%>" selected><%= agstrChikuTbl(1,0)%></option>
		<%for i=1 to ubound(agstrChikuTbl,2)%>
			<option value="<%= agstrChikuTbl(0,i)%>"><%= agstrChikuTbl(1,i)%></option>
		<%next%>
	</select></td>
<%end if%>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<select size="1" name="selShiire" style="WIDTH:205px" onchange="SyokuzaiClear(0)">
<%if agstrDefShiireCd = "0" or agstrDefShiireCd = "" then%>
	<option value="<%= agstrShiireTbl(0,0)%>" selected><%= agstrShiireTbl(1,0)%></option>
	<%for i=1 to ubound(agstrShiireTbl,2)%>
		<option value="<%= agstrShiireTbl(0,i)%>"><%= agstrShiireTbl(1,i)%></option>
	<%next
else
	for i=0 to ubound(agstrShiireTbl,2)
		if cstr(agstrDefShiireCd) = cstr(agstrShiireTbl(0,i)) then%>
			<option value="<%= agstrShiireTbl(0,i)%>" selected><%= agstrShiireTbl(1,i)%></option>
		<%else%>
			<option value="<%= agstrShiireTbl(0,i)%>"><%= agstrShiireTbl(1,i)%></option>
		<%end if
	next
end if%>
</select></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<table WIDTH="100%" BORDER="0" CELLSPACING="1" CELLPADDING="0">
<tr><td align="left" NOWRAP><font id="idSyokuzaiNm"><%= agstrDefSyokuzaiNm %></font></td><td align="right" NOWRAP>
<input type="button" value="食材選択" style="WIDTH:60px" name="btnSyokuzaiSentaku" onclick="asOpenSubWin(frmKoushin.selShiire.value,false,
'parent.opener.SyokuzaiKettei(apstrSyoCd,apstrSyoNm,apstrHonbu,apstrNewHonbu,apstrTenpo,apstrNewTenpo,apstrDate);',frmKoushin.hidSyokuzaiCd.value)">
</td></tr></table></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left" rowspan="2">
<%if agstrPhase = "1" then
	select case Request("hidBtnFlg")
	case "0","1"%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="if(ChkKoushin()){KoushinKaishi();}"><br>
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" onclick="GyoDelete();">
	<%case "2"	'削除行の時%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="if(ChkKoushin()){KoushinKaishi();}"><br>
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" disabled>
	<%end select
else%>
<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 50px" onclick="if(ChkKoushin()){KoushinKaishi();}"><br>
<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" disabled>
<%end if%>
</td></tr><tr>
	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<select name="selYear" style="WIDTH: 50px" onchange="csGetDayname();">
<%xTemp = left(cfSetDatetime(),4)
if agstrDefKaishibi = "" then
	%><option value="0" selected></option><%
	for i= cint(xTemp)-5 to cint(xTemp)+5%>
		<option value="<% = i %>"><% = i %></option>
	<%next%></select>年
	<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();"><option value="0" selected></option>
	<%for i=1 to 12%>
		<option value="<% = right("0" & i,2) %>"><% = i %></option>
	<%next%></select>月
	<select name="selDay" style="WIDTH: 40px" onchange="csGetDayname();"><option value="0" selected></option>
	<%for i=1 to 31%>
		<option value="<% = right("0" & i,2) %>"><% = i %></option>
	<%next%></select>日　<font id="WeekName">　</div></td>
<%else
	%><option value="0"></option><%
	for i= cint(xTemp)-5 to cint(xTemp)+5
		if cint(i) = cint(left(agstrDefKaishibi,4)) then%>
			<option selected value="<% = i %>"><% = i %></option>
		<%else%>
			<option value="<% = i %>"><% = i %></option>
		<%end if
	next%></select>年
	<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();"><option value="0"></option>
	<%for i=1 to 12
	if cint(i) = cint(mid(agstrDefKaishibi,6,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>月
	<select name="selDay" style="WIDTH: 40px" onchange="csGetDayname();"><option value="0"></option>
	<%for i=1 to 31
	if cint(i) = cint(right(agstrDefKaishibi,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>日<font id="WeekName"></div></td>
<%end if%>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<select size="1" name="selNewShiire" style="WIDTH:205px" onchange="SyokuzaiClear(1)">
<%if agstrDefShiireCd_New = "0" or agstrDefShiireCd_New = "" then%>
	<option value="0" selected>選択なし</option>
	<%for i=0 to ubound(agstrShiireTbl,2)%>
		<option value="<%= agstrShiireTbl(0,i)%>"><%= agstrShiireTbl(1,i)%></option>
	<%next
else%>
	<option value="0">選択なし</option>
	<%for i=0 to ubound(agstrShiireTbl,2)
		if cstr(agstrDefShiireCd_New) = cstr(agstrShiireTbl(0,i)) then%>
			<option value="<%= agstrShiireTbl(0,i)%>" selected><%= agstrShiireTbl(1,i)%></option>
		<%else%>
			<option value="<%= agstrShiireTbl(0,i)%>"><%= agstrShiireTbl(1,i)%></option>
		<%end if
	next
end if%>
</select></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<table WIDTH="100%" BORDER="0" CELLSPACING="1" CELLPADDING="0">
<tr><td align="left" NOWRAP><font id="idNewSyokuzaiNm"><%= agstrDefSyokuzaiNm_New %></font></td><td align="right" NOWRAP>
<%if agstrDefShiireCd_New = "0" or agstrDefShiireCd_New = "" then%>
<input type="button" value="食材選択" style="WIDTH:60px" name="btnNewSyokuzaiSentaku" disabled onclick="asOpenSubWin(frmKoushin.selNewShiire.value,true,
'parent.opener.NewSyokuzaiKettei(apstrSyoCd,apstrSyoNm,apstrHonbu,apstrNewHonbu,apstrTenpo,apstrNewTenpo,apstrDate);',frmKoushin.hidSyokuzaiCd.value)">
<%else%>
<input type="button" value="食材選択" style="WIDTH:60px" name="btnNewSyokuzaiSentaku" onclick="asOpenSubWin(frmKoushin.selNewShiire.value,true,
'parent.opener.NewSyokuzaiKettei(apstrSyoCd,apstrSyoNm,apstrHonbu,apstrNewHonbu,apstrTenpo,apstrNewTenpo,apstrDate);',frmKoushin.hidSyokuzaiCd.value)">
<%end if%>
</td></tr></table>
</td></tr>
</table>
<input type="hidden" name="hidPhase">
<input type="hidden" name="hidKigyoCd" value="<% = agstrHKigyoCd %>">
<input type="hidden" name="hidSyokuzaiCd" value="<% = agstrSyokuzaiCd %>">
<input type="hidden" name="hidChikuCd_before" value="<% = agstrDefChikuCd %>">
<input type="hidden" name="hidChikuCd">
<input type="hidden" name="hidShiireCd">
<input type="hidden" name="hidGSyokuzaiCd">
<input type="hidden" name="hidHonbu">
<input type="hidden" name="hidTenpo">
<input type="hidden" name="hidTKaishi">
<input type="hidden" name="hidNHonbu">
<input type="hidden" name="hidNTenpo">
<input type="hidden" name="hidKaishi">
<input type="hidden" name="hidShiireCd_N">
<input type="hidden" name="hidGSyokuzaiCd_N">
<input type="hidden" name="hidHonbu_N">
<input type="hidden" name="hidTenpo_N">
<input type="hidden" name="hidTKaishi_N">
<input type="hidden" name="hidNHonbu_N">
<input type="hidden" name="hidNTenpo_N">
<input type="hidden" name="hidChikuNm">
<input type="hidden" name="hidShiireNm">
<input type="hidden" name="hidGSyokuzaiNm">
<input type="hidden" name="hidShiireNm_N">
<input type="hidden" name="hidGSyokuzaiNm_N">
<input type="hidden" name="hidGyoNo">
<% if agstrPhase = "1" then		'修正%>
<input type="hidden" name="selChiku" value="<% = agstrDefChikuCd %>">
<%end if%>
</form>
</table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--
var SyokuzaiCd='<% = agstrDefSyokuzaiCd %>';
var SyokuzaiNm="<% = agstrDefSyokuzaiNm %>";
var HonbuTanka=<% = agstrDefHonbuTanka %>;
var NewHonbuTanka=<% = agstrDefNewHonbuTanka %>;
var TenpoTanka=<% = agstrDefTenpoTanka %>;
var NewTenpoTanka=<% = agstrDefNewTenpoTanka %>;
var Tankakaishi="<% = agstrDefDate %>";
var SyokuzaiCd_New='<% = agstrDefSyokuzaiCd_New %>';
var SyokuzaiNm_New="<% = agstrDefSyokuzaiNm_New %>";
var HonbuTanka_New=<% = agstrDefHonbuTanka_New %>;
var NewHonbuTanka_New=<% = agstrDefNewHonbuTanka_New %>;
var TenpoTanka_New=<% = agstrDefTenpoTanka_New %>;
var NewTenpoTanka_New=<% = agstrDefNewTenpoTanka_New %>;
var Tankakaishi_New="<% = agstrDefDate_New %>";
var xGyoNo=<%= agstrSyuseiNo %>;

history.forward();	//ブラウザの戻るボタンを無効化
//更新チェック
function ChkKoushin(){
	if (SyokuzaiCd == '0'){
		alert("業者食材を選択してください");frmKoushin.btnSyokuzaiSentaku.focus();
		return false;}
	if (frmKoushin.selNewShiire.value == 0){
		if (frmKoushin.selYear.value!=0 || frmKoushin.selMonth.value!=0 || frmKoushin.selDay.value!=0){
			alert("新仕入先を選択してください");frmKoushin.selNewShiire.focus();
			return false;}
		SyokuzaiNm_New = 0;
		HonbuTanka_New = 0;
		NewHonbuTanka_New = 0;
		TenpoTanka_New = 0;
		NewTenpoTanka_New = 0;
		Tankakaishi_New = 0;
		return true;
	}else{
		if (SyokuzaiCd_New == '0'){
			alert("新業者食材を選択してください");frmKoushin.btnNewSyokuzaiSentaku.focus();
			return false;}
		//単価開始日のチェック
		if (frmKoushin.selYear.value==0){
			alert("年を入力してください");frmKoushin.selYear.focus();
			return false;}
		if (frmKoushin.selMonth.value==0){
			alert("月を入力してください");frmKoushin.selMonth.focus();
			return false;}
		if (frmKoushin.selDay.value==0){
			alert("日を入力してください");frmKoushin.selDay.focus();
			return false;}
		if (csChkDate()==false){
			return false;}
		return true;}
}
//日付チェック
function csChkDate(){
<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
return true;
}
var subWin;
//食材検索画面呼び出し
function asOpenSubWin(apintSiireCd,apbolNew,apstrProc,apstrSyokuzai){
	var url;
	var option;
	url = 'subwin/syokuzai_serch.asp?cgintSiireCd=' 
	+ apintSiireCd + '&cgbolNew=' + apbolNew + '&cgstrProc=' + apstrProc + '&cgstrSyokuzai=' + apstrSyokuzai;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWin = window.open(url,'subWindow',option)	
}
function CloseWindow()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//食材決定
function SyokuzaiKettei(apstrSyoCd,apstrSyoNm,apstrHonbu,apstrNewHonbu,apstrTenpo,apstrNewTenpo,apstrDate){
	idSyokuzaiNm.innerText = apstrSyoNm;
	SyokuzaiCd = apstrSyoCd;
	SyokuzaiNm = apstrSyoNm;
	HonbuTanka = apstrHonbu;
	NewHonbuTanka = apstrNewHonbu;
	TenpoTanka = apstrTenpo;
	NewTenpoTanka = apstrNewTenpo;
	Tankakaishi = apstrDate;
}
//新食材決定
function NewSyokuzaiKettei(apstrSyoCd,apstrSyoNm,apstrHonbu,apstrNewHonbu,apstrTenpo,apstrNewTenpo,apstrDate){
	idNewSyokuzaiNm.innerText = apstrSyoNm;
	SyokuzaiCd_New = apstrSyoCd;
	SyokuzaiNm_New = apstrSyoNm;
	HonbuTanka_New = apstrHonbu;
	NewHonbuTanka_New = apstrNewHonbu;
	TenpoTanka_New = apstrTenpo;
	NewTenpoTanka_New = apstrNewTenpo;
	Tankakaishi_New = apstrDate;
}
//食材クリア
function SyokuzaiClear(xSel){
	if (xSel == 0){
	//旧食材クリア
		idSyokuzaiNm.innerText = "";
		SyokuzaiCd = 0;
		SyokuzaiNm = "";
		HonbuTanka = 0;
		NewHonbuTanka = 0;
		TenpoTanka = 0;
		NewTenpoTanka = 0;
		Tankakaishi = "";
	}else{
	//新食材クリア
		idNewSyokuzaiNm.innerText = "";
		SyokuzaiCd_New = 0;
		SyokuzaiNm_New = "";
		HonbuTanka_New = 0;
		NewHonbuTanka_New = 0;
		TenpoTanka_New = 0;
		NewTenpoTanka_New = 0;
		Tankakaishi_New = "";
	}
	if (frmKoushin.selNewShiire.value == 0){
		frmKoushin.btnNewSyokuzaiSentaku.disabled = true;
	}else{
		frmKoushin.btnNewSyokuzaiSentaku.disabled = false;}
	return;
}
//更新開始
function KoushinKaishi(){
	var xDefChikuCd=<%=agstrDefChikuCd%>;
	//新規登録データの重複チェック
	if (parent.fraTable.JufukuChk(frmKoushin.selChiku.value,xDefChikuCd) == false){
		alert("地区ｺｰﾄﾞ「" + frmKoushin.selChiku.value + "」はすでに登録済みです");frmKoushin.selChiku.focus();
		return;
	}
	document.frmKoushin.hidPhase.value = 2;
	document.frmKoushin.hidChikuCd.value = frmKoushin.selChiku.value;
	document.frmKoushin.hidShiireCd.value = frmKoushin.selShiire.value;
	document.frmKoushin.hidGSyokuzaiCd.value = SyokuzaiCd;
	document.frmKoushin.hidHonbu.value = HonbuTanka;
	document.frmKoushin.hidTenpo.value = TenpoTanka;
	document.frmKoushin.hidTKaishi.value = Tankakaishi;
	document.frmKoushin.hidNHonbu.value = NewHonbuTanka;
	document.frmKoushin.hidNTenpo.value = NewTenpoTanka;
	document.frmKoushin.hidKaishi.value = frmKoushin.selYear.value + "/" + frmKoushin.selMonth.value + "/" + frmKoushin.selDay.value;
	document.frmKoushin.hidShiireCd_N.value = frmKoushin.selNewShiire.value;
	document.frmKoushin.hidGSyokuzaiCd_N.value = SyokuzaiCd_New;
	document.frmKoushin.hidHonbu_N.value = HonbuTanka_New;
	document.frmKoushin.hidTenpo_N.value = TenpoTanka_New;
	document.frmKoushin.hidTKaishi_N.value = Tankakaishi_New;
	document.frmKoushin.hidNHonbu_N.value = NewHonbuTanka_New;
	document.frmKoushin.hidNTenpo_N.value = NewTenpoTanka_New;
	<% if agstrPhase = "1" then		'修正%>
	document.frmKoushin.hidChikuNm.value = '<% = agstrDefChikuNm %>';
	<%else%>
	document.frmKoushin.hidChikuNm.value = frmKoushin.selChiku.options[frmKoushin.selChiku.selectedIndex].text;
	<%end if%>
	document.frmKoushin.hidShiireNm.value = frmKoushin.selShiire.options[frmKoushin.selShiire.selectedIndex].text;
	document.frmKoushin.hidGSyokuzaiNm.value = SyokuzaiNm;
	document.frmKoushin.hidShiireNm_N.value = frmKoushin.selNewShiire.options[frmKoushin.selNewShiire.selectedIndex].text;
	document.frmKoushin.hidGSyokuzaiNm_N.value = SyokuzaiNm_New;
	document.frmKoushin.hidGyoNo.value = xGyoNo;
	document.frmKoushin.submit();
}
//行削除
function GyoDelete(){
	//データ修正済みフラグON
	parent.fraTitle.KakuninFlg = true;
	
	if (xGyoNo >= 100){
	//新規登録分の削除
		parent.fraTable.TourokuSakujo(xGyoNo);
	}else{
		if (parent.fraTable.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value == 0){
		//指定行を削除行（灰色）に
			parent.fraTable.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value = 2;
			parent.fraTable.trGyo<%= agstrSyuseiNo %>.style.backgroundColor = "Gray";
			parent.fraTable.trGyoSec<%= agstrSyuseiNo %>.style.backgroundColor = "Gray";}
	}
	frmKoushin.submit();
}
-->
</script>
</html>
<%	
End sub
%>

<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong>地区ｺｰﾄﾞ「<% = Request("hidChikuCd") %>」はすでに登録済みです<br></strong></font>
	<form action="update.asp" method="post" name="frmKoushin" target="fraUpdate">
	<input type="submit" value="戻る" style="HEIGHT: 23px; WIDTH: 80px">
	<input type="hidden" name="hidKigyoCd" value="<% = agstrHKigyoCd %>">
	<input type="hidden" name="hidSyokuzaiCd" value="<% = agstrSyokuzaiCd %>">
	</form>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 99
'表示データ無し
%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" size="4"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>