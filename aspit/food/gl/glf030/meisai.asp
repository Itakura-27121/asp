<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: meisai.asp
'*  版数			: 001
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************

Response.Buffer = TRUE 
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function CommandRedraw()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
function afKoushin_Chk()
{	
	if((document.frmMeisai.hidPhase.value==2)==true){
		if (confirm("更新しますか？")==false){
		return false;}}
	//更新時入力項目チェック
	var i = 0;
	var n = document.frmMeisai.hidMenuCnt.value;
	var xObject;
	while(i < n)
	{
		document.frmMeisai.elements['txtSuryo' + i].onchange();	
		i++;
	}
	while(i < n)
	{
		xObject = document.frmMeisai.elements['txtSuryo' + i];
		if (xObject.value == ''){return}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"数量")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,9,1)==false){xObject.value = 0;return false;}
		if (afPluschk(xObject)==false){return false;}
		cfFormatNumber(xObject,9,1,1,false)
		
		i++
	}
	return true
}
function afChange(xNumber,xBaika,xKingaku)
{	
	var xObject =  document.frmMeisai.elements['txtSuryo' + xNumber];		//数量
	var xGaku = cfChgStrToNum(document.frmMeisai.elements['hidBaika' + xNumber].value);	//売価
	var kingaku;	//売価金額
	var Cgaku	//カンマ付き売価金額
	var Suu;	//数量
	var Ara;	//粗利
	var Cara;	//カンマ付き粗利
	var Gen;	//原価金額
	
	if (xObject.value == ''){return}
	xObject.value = cfChgStrToNum(xObject.value)
	if (csFuncIsBlank(xObject,"数量")==false){return false;}
	if (csFuncToHankaku(xObject)==false){return false;}
	if (csFuncIsNumeric2(xObject,9,1)==false){xObject.value = 0;return false;}
	if (afPluschk(xObject)==false){return false;}
	
	Suu = xObject.value;
		
	kingaku = eval(xGaku) * Number(Suu);	
	kingaku = afCanma(kingaku);
	xKingaku.innerHTML = kingaku;										//金額(カンマ付き)
		
	cfFormatNumber(xObject,9,1,1,false)
}

function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
}
function afCanma(xNum)
{	
	/* カンマ編集を行う */
	var xNumeric;
	var v_point;
	var v_result = "";
	var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	
	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
	 
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
-->
</script>

<%
call cfFormatNumber				'カンマフォーマット

Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agintMenuBumonCd			'ﾒﾆｭｰ部門CD
Dim agstrMenuCd					'ﾒﾆｭｰCD
Dim agintJyouken				'曜日orﾒﾆｭｰ
Dim agintYoubi					'曜日区分
Dim agstrSql
Dim agintMenuCnt
Dim agvalTblData()				'検索結果データ配列
Dim agvalMenuData()				'検索結果データ配列
Dim agvalUseTbl()				'更新時データ格納テーブル

Dim agstrSessionID
Dim agstrSysDate
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
dim agintPhase			
Dim agintHyojiKensu
	
call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintindex
Dim apError

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'引継情報取得
	call GetRequestdate
	
	if agintJyouken = 0 then	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆曜日別☆☆☆☆☆☆☆☆☆☆☆☆☆
		select case  request("hidPhase")
		case 0				'★★★★検索ボタン押下時★★★★
			'Wkテーブル作成処理
			if MakeWktable = false then exit sub
			'検索
			if GetWkDate = false then exit sub
			'HTML表示
			call SetHTML
		case 1				'★★★★ページボタン押下時★★★★
			'Wk更新データ取得
			call asGetWkKoushinData 
			'Wkテーブル更新処理
			if afWkKoushin = false then 
				call asErrorHTML(apintError)
				exit sub		
			end if
			'検索
			if GetWkDate = false then exit sub
			'HTML表示
			call SetHTML
		case 2				'★★★★更新ボタン押下時★★★★		
			'Wkデータ取得
			call asGetWkKoushinData 
			'Wkテーブル更新処理
			if afWkKoushin = false then	
				call asErrorHTML(apintError)
				exit sub		
			end if
					
			'データベース接続
			if not(cfConnectDatabase) then		
				call asErrorHTML(SQL_NG)
				exit sub
			end if	
			'ﾄﾗﾝｻﾞｸｼｮﾝ
			objConn.BeginTrans					
			for apintindex = 0 to 2
				select case apintindex
				case 0
					'既存データの削除
					apError = afDelete
				case 1
					'WKからデータ取得
					apError = afWkDataGet
				case 2
					'データ登録
					apError = afKoushin
				end select
				if apError = false then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					'接続解除
					call cfCloseDatabase
					exit sub
				end if 
			next
			'ｺﾐｯﾄ
			objConn.CommitTrans							
			'接続解除
			call cfCloseDatabase			
			'メッセージHTML表示
			call asEndHTML(3)
		end select
	else					'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆メニュー別☆☆☆☆☆☆☆☆☆☆☆☆☆
		select case  request("hidPhase")
		case 0				'★★★★検索ボタン押下時★★★★
			'検索
			if GetDate = false then exit sub
			'HTML表示
			call SetHTMLWeek
		case 2				'★★★★更新ボタン押下時★★★★
			
			'データベース接続
			if not(cfConnectDatabase) then		
				call asErrorHTML(SQL_NG)
				exit sub
			end if	
			'ﾄﾗﾝｻﾞｸｼｮﾝ
			objConn.BeginTrans					
			for apintindex = 0 to 2
				select case apintindex
				case 0
					'既存データの削除
					apError = afDelete
				case 1
					'画面からデータ取得
					apError = afDataGet
				case 2
					'データ登録
					apError = afKoushin
				end select
				if apError = false then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans		
					'接続解除
					call cfCloseDatabase
					exit sub
				end if 
			next
			'ｺﾐｯﾄ
			objConn.CommitTrans							
			'接続解除
			call cfCloseDatabase			
			'メッセージHTML表示
			call asEndHTML(3)
		end select	
	end if
	
end sub

sub GetRequestdate
'************************************************************************
'*  関数名　　: sub GetRequestdate() 
'*  版数　　　: 001
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrDateY
	Dim apstrDateM
	Dim apstrDateD

	aglngKigyoCd = Request("hidKigyoCd")
	agintkbn = request("hidkbn")									'本・支店区分
	agintJyouken = request("rdoJyoken")								'検索条件
	agstrMenuCD = request("txtMenuCD")								'ﾒﾆｭｰCD
	agintYoubi = request("selYoubi")								'曜日区分
	if agintkbn = 1 then  '本部
		agintTenpo = request("selTenpo")
	else				  '店舗
		agintTenpo = request("selTenpo")
	end if
	agintMenuBumonCd = Request("selMenuBumon")						'ﾒﾆｭｰ部門CD
	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	agintKensakuHoko = Request("hidKensakuHoukou")					'検索方向
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 1:改ページ 2:更新)
	agintRcdNum		= cint(Request("hidRcdNumber"))					'検索開始位置
	agintHyojiKensu = request("selKensu")							'表示件数
	agintMenuCnt = cint(request("hidMenuCnt"))
end sub

sub asGetWkKoushinData
'************************************************************************
'*  関数名　　: sub asGetWkKoushinData() 
'*  版数　　　: 001
'*  機能概要　: 画面からデータ取得(改ページ時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintidx
		
	redim preserve agvalUseTbl(4,agintMenuCnt-1)
	for apintidx = 0 to agintMenuCnt-1
			agvalUseTbl(0,apintidx) = agstrSessionID							'セッションID
			agvalUseTbl(1,apintidx) = agstrSysDate								'作成日付
			agvalUseTbl(2,apintidx) = request("hidBumonCd" & apintidx & "")		'ﾒﾆｭｰ部門CD
			agvalUseTbl(3,apintidx) = request("hidMenuCd" & apintidx & "")		'ﾒﾆｭｰCD
			agvalUseTbl(4,apintidx) = ccur(cfSetZero(request("txtSuryo" & apintidx & "")))		'数量
	next
	
end sub

function afWkDataGet
'************************************************************************
'*  関数名　　: function afWkDataGet() 
'*  版数　　　: 001
'*  機能概要　: WKからデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintTemp
Dim apSysDate

	afWkDataGet = false
	
	agstrsql = "select " & agintYoubi & ",ﾒﾆｭｰCD,数量 from WL_曜日別ﾒﾆｭｰ where  SESSIONID = " & agstrSessionID & " and 作成日時= '" & agstrSysDate &"' "
	select case cfMkArraySearchData(agstrSql,apintTemp,agvalUseTbl,false)	'検索データの取得
	case SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		call asEndHTML(2)	'必要なデータが存在しない
		exit function
	end select

	afWkDataGet = true
	
end function

function afDataGet
'************************************************************************
'*  関数名　　: function afWkDataGet() 
'*  版数　　　: 001
'*  機能概要　: 画面からデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx

	afDataGet = false
	
	redim preserve agvalUseTbl(2,6)
	for apintidx = 0 to 6
		agvalUseTbl(0,apintidx) = ccur(request("hidYoubi" & apintidx & ""))		'曜日区分
		agvalUseTbl(1,apintidx) = request("txtMenuCD")							'ﾒﾆｭｰCD
		agvalUseTbl(2,apintidx) = ccur(cfSetZero(request("txtSuryo" & apintidx & "")))		'数量
	next
	
	afDataGet = true

end function

function afDelete
'************************************************************************
'*  関数名　　: function afDelete() 
'*  版数　　　: 001
'*  機能概要　: 既存データの削除
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'*          　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apMenuCD()
Dim apTemp
Dim apintidx

	afDelete = false
	
	if agintJyouken = 0 then
	
		if agintMenuBumonCd <> "NOSELECT" then
			agstrsql = "select ﾒﾆｭｰCD from M_店舗ﾒﾆｭｰ where 企業CD = "& aglngKigyoCD
			agstrsql = agstrsql & " and 店舗CD = " & agintTenpo		
			agstrsql = agstrsql & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & agintMenuBumonCd
		
			select case cfMkArraySearchData(agstrSql,apTemp,apMenuCD,false)	'検索データの取得
			case SQL_NG
				call asErrorHTML(SQL_NG)
				exit function
			case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
				call asErrorHTML(12)
				exit function
			case SQL_DATA_NONE
				call asErrorHTML(12)	
				exit function
			end select
		end if
		
		agstrsql = "delete from H_曜日別ﾒﾆｭｰ出数F "
		agstrsql = agstrsql & " where H_曜日別ﾒﾆｭｰ出数F.企業CD = " & aglngKigyoCD 
		agstrsql = agstrsql & " and H_曜日別ﾒﾆｭｰ出数F.店舗CD = " & agintTenpo
		agstrsql = agstrsql & " and 曜日区分 = " & agintYoubi
		
		if agintMenuBumonCd <> "NOSELECT" then
			for apintidx = 0 to ubound(apMenuCD,2)
				if apintidx = 0 then
				agstrsql = agstrsql & " and (ﾒﾆｭｰCD = '" & apMenuCD(0,apintidx) & "'"
				else
					agstrsql = agstrsql & " or ﾒﾆｭｰCD = '" & apMenuCD(0,apintidx) & "'"
				end if
			next
			agstrsql = agstrsql & " )"
		end if
		
	else
		agstrSQL = "delete from H_曜日別ﾒﾆｭｰ出数F where 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpo
		agstrSQL = agstrSQL & " and ﾒﾆｭｰCD = '" & agstrMenuCD & "'"
	end if
	
	if cfExecSql(agstrsql) = false then
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	afDelete = true
	
end function

function afWkKoushin
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: 改ページ時Workにデータ更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'*          　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim apintidx
	
	afWkKoushin  = false
	
	IF cfConnectDatabase = FALSE then
		call asErrorHTML(SQL_NG)
		EXIT FUNCTION
	END IF
	
	for apintidx = 0 to ubound(agvalUseTbl,2)
		if agvalUseTbl(4,apintidx) <> "0" then
	
			agstrSQL = "update WL_曜日別ﾒﾆｭｰ set 数量 = " & ccur(agvalUseTbl(4,apintidx))
			agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
			agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
			agstrSQL = agstrSQL & " and ﾒﾆｭｰ部門CD = " & agvalUseTbl(2,apintidx)
			agstrSQL = agstrSQL & " and ﾒﾆｭｰCD = '" & agvalUseTbl(3,apintidx) & "'"
					
			if cfExecSql(agstrSQL) = false then
				call cfCloseDatabase 
				Response.Write agstrSQL
				call asErrorHTML(SQL_NG)
				exit function
			end if
		end if
	next
	
	call cfCloseDatabase 
	afWkKoushin  = true
	
end function

function afKoushin
'************************************************************************
'*  関数名　　: function afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'*          　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim apintidx
	Dim apstrDate
	
	apstrDate = cfSetdatetime()
	afKoushin  = false
	
	for apintidx = 0 to ubound(agvalUseTbl,2)
		if clng(agvalUseTbl(2,apintidx)) <> 0 then
	
			agstrSQL = "insert into H_曜日別ﾒﾆｭｰ出数F (企業CD,店舗CD,曜日区分,ﾒﾆｭｰCD,数量,ﾕｰｻﾞID,更新日付)"
			agstrSQL = agstrSQL & " values(" & aglngKigyocd & "," & agintTenpo & "," & agvalUseTbl(0,apintidx)
			agstrSQL = agstrSQL & " ,'" & agvalUseTbl(1,apintidx) & "'," & agvalUseTbl(2,apintidx)
			agstrSQL = agstrSQL & " ,'" & Session("LogonID") & "','" & apstrDate & "')"
			if cfExecSql(agstrSQL) = false then
				call asErrorHTML(SQL_NG)
				exit function
			end if
		end if
	next
	
	afKoushin  = true
	
end function

function GetWkDate()
'************************************************************************
'*  関数名　　: function GetWkDate() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブルデータの検索()
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintSerCnt
	Dim apintSerData()
	GetWkDate = false
	agstrsql = " SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,売価 FROM WL_曜日別ﾒﾆｭｰ WHERE SESSIONID = '" & agstrSessionID & "' and 作成日時= '" & agstrSysDate &"' " & _
			   " ORDER BY ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD asc"
	
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)
	select case agintResultFlg
	case SQL_DATA_NONE			'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		call asErrorHTML(SQL_DATA_DEL)
		exit function
	case SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
	end select

	GetWkDate = true
end function

function GetDate()
'************************************************************************
'*  関数名　　: function GetDate() 
'*  版数　　　: 001
'*  機能概要　: データの検索(メニュー別検索時)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'*          　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	GetDate = false
	
	agstrsql = "select M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
	agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,数量,M_店舗ﾒﾆｭｰ.売価,"
	agstrsql = agstrsql & " case when 曜日区分 is null then 8 else 曜日区分 end as  曜日区分"
	agstrsql = agstrsql & " from M_店舗ﾒﾆｭｰ left join H_曜日別ﾒﾆｭｰ出数F "
	agstrsql = agstrsql & " on H_曜日別ﾒﾆｭｰ出数F.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
	agstrsql = agstrsql & " and H_曜日別ﾒﾆｭｰ出数F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
	agstrsql = agstrsql & " and H_曜日別ﾒﾆｭｰ出数F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	agstrsql = agstrsql & " left join M_店舗ﾒﾆｭｰ部門 "
	agstrsql = agstrsql & " on M_店舗ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD " 
	agstrsql = agstrsql & " and M_店舗ﾒﾆｭｰ.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD "
	agstrsql = agstrsql & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
	agstrsql = agstrsql & " where M_店舗ﾒﾆｭｰ.企業CD = " & aglngKigyocd
	agstrsql = agstrsql & " and M_店舗ﾒﾆｭｰ.店舗CD = " & agintTenpo
	agstrsql = agstrsql & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = '" & agstrMenuCD & "'"
	agstrsql = agstrsql & " order by 曜日区分"
	
	select case cfMkArraySearchData(agstrSql,agintRcdCnt,agvalTblData,true)	'検索データの取得
	case SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		call asErrorHTML(SQL_DATA_DEL)
		exit function
	case SQL_DATA_NONE
		call asErrorHTML(SQL_DATA_NONE)	
		exit function
	end select

	GetDate = true
end function

function MakeWktable
'************************************************************************
'*  関数名　　: function MakeWktable() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブル格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 初回限定
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
	Dim apintindex
	Dim apintSerData()
	Dim apintSerCnt
	Dim apintCnt
	Dim apintMGC
	
	agstrSessionID = session.SessionID
	agstrSysDate = cfSetdatetime()				'作成日付
	
	MakeWktable = false
	IF cfConnectDatabase = FALSE then
		call asErrorHTML(SQL_NG)
		EXIT FUNCTION
	END IF
	
	agstrsql = "insert into WL_曜日別ﾒﾆｭｰ (SESSIONID,作成日時,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,売価) "
	agstrsql = agstrsql & "select '" & agstrSessionID & "','" & agstrSysDate & "',"
	agstrsql = agstrsql & "M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,"
	agstrsql = agstrsql & "cast(M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 as varchar(20)),"
	agstrsql = agstrsql & "M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,"
	agstrsql = agstrsql & "cast(M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 as varchar(20)),"
	agstrsql = agstrsql & "case when H_曜日別ﾒﾆｭｰ出数F.数量 is null then 0 else H_曜日別ﾒﾆｭｰ出数F.数量 end,"
	agstrsql = agstrsql & "case when M_店舗ﾒﾆｭｰ.売価 is null then 0 else M_店舗ﾒﾆｭｰ.売価 end "
	agstrsql = agstrsql & "from M_店舗ﾒﾆｭｰ "
	agstrsql = agstrsql & "left join (select * from H_曜日別ﾒﾆｭｰ出数F where 曜日区分 = " & agintYoubi & ") as H_曜日別ﾒﾆｭｰ出数F "
	agstrsql = agstrsql & "on M_店舗ﾒﾆｭｰ.企業CD = H_曜日別ﾒﾆｭｰ出数F.企業CD "
	agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.店舗CD = H_曜日別ﾒﾆｭｰ出数F.店舗CD " 
	agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = H_曜日別ﾒﾆｭｰ出数F.ﾒﾆｭｰCD "
	agstrsql = agstrsql & "left join M_店舗ﾒﾆｭｰ部門  "
	agstrsql = agstrsql & "on M_店舗ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD "
	agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD "
	agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
	agstrsql = agstrsql & "where M_店舗ﾒﾆｭｰ.企業CD = " & aglngKigyoCD
	agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.店舗CD = " & agintTenpo
	if agintMenuBumonCd <> "NOSELECT" then
		agstrsql = agstrsql & "and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & agintMenuBumonCd
	END IF
	agstrsql = agstrsql & " order by M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
	select case cfExecSql(agstrSql)
	case FALSE
		call cfCloseDatabase 
		call asErrorHTML(999)
		exit function
	case true	'必要なﾃﾞｰﾀがあった場合
		call cfCloseDatabase 
	end select
	
	MakeWktable = true
	
end function

function SetHTMLWeek
'************************************************************************
'*  関数名　　: function SetHTMLWeek()
'*  版数　　　: 001
'*  機能概要　: HTML文作成(ﾒﾆｭｰ別)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim xindex
Dim apintidx
Dim apstrYoubi
Dim aplngBaika
	for xindex = 0 to ubound(agvalTblData,2)
		if isnull(agvalTblData(5,xindex)) = false then
			aplngBaika = agvalTblData(5,xindex)
		end if
	next
%>
<body onload="CommandRedraw();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<center>
	<table height="20px" WIDTH="600px"><tr><td nowrap align="right"><font style="WIDTH: 75px" width=75px color="red">出数は10万円単位</font></td></tr></table>
	<table WIDTH="600px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GL_TABLE_BORDERCOLOR %>" bordercolordark="<% = GL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GL_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="20%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
		</td>
		<td width="30%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ部門名称</font></td>
		</td>
		<td width="20%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
		</td>
		<td width="30%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ名称</font></td>
		</td>
	</tr>
	<tr height="20px">
		<td width="20%"  align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
			<label id="lblMenuBumonCD<%=apintidx%>" ><%=cfSetSpace(agvalTblData(0,0))%></label>
		</td>
		<td width="30%" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
			<label id="lblMenuBumonNM<%=apintidx%>" ><%=cfSetSpace(agvalTblData(1,0))%></label>
		</td>
		<td width="20%" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
			<label id="lblMenuCD<%=apintidx%>" ><%=cfSetSpace(agvalTblData(2,0))%></label>
		</td>
		<td width="30%" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
			<label id="lblMenuNM<%=apintidx%>" ><%=cfSetSpace(agvalTblData(3,0))%></label>
		</td>
	</tr>
	</table>
	<table WIDTH="600px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GL_TABLE_BORDERCOLOR %>" bordercolordark="<% = GL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GL_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="10%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">曜日</font></td>
		</td>
		<td width="30%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">数量</font></td>
		</td>
		<td width="30%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">売価</font></td>
		</td>
		<td width="30%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap>
			<font color="white">金額</font></td>
		</td>
	</tr>
	<%xindex = 0
	for apintidx = 0 to 6
		select case apintidx
		case 0
			apstrYoubi = "日曜日"
		case 1
			apstrYoubi = "月曜日"
		case 2
			apstrYoubi = "火曜日"
		case 3
			apstrYoubi = "水曜日"
		case 4
			apstrYoubi = "木曜日"
		case 5
			apstrYoubi = "金曜日"
		case 6
			apstrYoubi = "土曜日"
		end select%>
	<tr>
		<td width="10%" height="17px"  align="center" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
			<label id="lblYoubi<%=apintidx%>" ><%=apstrYoubi%></label>
			<input type="hidden" name="hidYoubi<%=apintidx%>" value="<%=cint(apintidx) + 1%>">
		</td>
		<%if xindex <= ubound(agvalTblData,2) then
			if cint(apintidx) + 1 = cint(agvalTblData(6,xindex)) then%>
				<td width="30%" height="17px" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<input type=text onchange="afChange(<%=apintidx%>,lblBaika<%=apintidx%>,lblKingaku<%=apintidx%>);" maxlength=13 style="width:100%;height:20px;text-align:right" name="txtSuryo<%=apintidx%>" value="<%=afSetsu(agvalTblData(4,xindex))%>"></input>
				</td>
				<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<label id="lblBaika<%=apintidx%>" ><%=cfChgKingaku(aplngBaika)%></label>
					<input type="hidden" name="hidBaika<%=apintidx%>"  value="<%=aplngBaika%>">
				</td>
				<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<label id="lblKingaku<%=apintidx%>" ><%=cfChgKingaku(ccur(agvalTblData(4,xindex))*ccur(agvalTblData(5,xindex)))%></label>
				</td>
			<%	xindex = xindex + 1
			else%>
				<td width="30%" height="17px" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<input type=text onchange="afChange(<%=apintidx%>,lblBaika<%=apintidx%>,lblKingaku<%=apintidx%>);" maxlength=13 style="width:100%;height:20px;text-align:right" name="txtSuryo<%=apintidx%>" value=""></input>
				</td>
				<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<label id="lblBaika<%=apintidx%>" ><%=cfChgKingaku(aplngBaika)%></label>
					<input type="hidden" name="hidBaika<%=apintidx%>"  value="<%=aplngBaika%>">
				</td>
				<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
					<label id="lblKingaku<%=apintidx%>" >0</label>
				</td>

			<%end if%>
		<%else%>
			<td width="30%" height="17px" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afChange(<%=apintidx%>,lblBaika<%=apintidx%>,lblKingaku<%=apintidx%>);" maxlength=13 style="width:100%;height:20px;text-align:right" name="txtSuryo<%=apintidx%>" value=""></input>
			</td>
			<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblBaika<%=apintidx%>" ><%=cfChgKingaku(aplngBaika)%></label>
				<input type="hidden" name="hidBaika<%=apintidx%>"  value="<%=aplngBaika%>">
			</td>
			<td width="30%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblKingaku<%=apintidx%>" >0</label>
			</td>
		<%end if%>
	</tr>
	<%next%>
	</table>
	<INPUT type="hidden" name="selKensu" value=<% = agintHyojiKensu %>>				<!--表示件数-->
	<input type="hidden" name="selTenpo" value="<%=agintTenpo%>">					<!--店舗コード-->
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">				<!--企業コード-->
	<input type="hidden" name="selMenuBumon" value="<%=agintMenuBumonCd%>">			<!--ﾒﾆｭｰ部門コード-->
	<input type="hidden" name="hidMenuCnt" value="<%=agintMenuCnt%>">				<!--ページ件数-->
	<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">			<!--セッションID-->
	<INPUT TYPE="HIDDEN" NAME="hidSysDate" VALUE="<%=agstrSysDate%>" >				<!--作成日時-->
	<INPUT type="hidden" name="hidPhase">											<!--ﾌｪｲｽﾞ-->
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"	 value=<%=Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ  '-->
	<input type="hidden" name="selYoubi" value="<%=agintYoubi%>">
	<input type="hidden" name="txtMenuCD" value="<%=agstrMenuCD%>">
	<input type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">
	</form>
	</body>
	</html>
<%
end function

function afSetsu(xNum)
'************************************************************************
'*  関数名　　: afSetsu
'*  版数　　　: 001
'*  機能概要　: 数量のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/10/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	if trim(xNum)="" or isNull(xNum) or xNum="0" then
		afSetsu=""
	else
		afSetsu=FormatNumber(xNum,1,-1,0,-1)
	end if
	
	
end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成(曜日別)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim i
	dim apintIdx
	dim dateF
	dim apintIndex
	DIM aplngSuryo
	Dim aplngBaika
	Dim aplngArari%>
	<body onload="CommandRedraw();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<center>
	<!--ページ検索部-->
<% 		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width="700px">
					<TR><TD width=16%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
						<TD width=12%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
					<TD width=40%>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = GL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = GL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = GL_TABLE_BORDERCOLORLIGHT %>>
								
								<TD NOWRAP ALIGN="center" bgcolor=<% = GL_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
						</TABLE>	
					</TD>
					<TD width=12%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
					<TD width=20% NOWRAP align="right"><font style="WIDTH: 75px" width=75px color="red">出数は10万円単位</font></TD>
					</TR>
				</TABLE>			
<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width="700px">
					<TR><TD width=16%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
					<TD  width=12% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=40% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = GL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = GL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = GL_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = GL_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=12% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					<TD width=20% NOWRAP align="right"><font style="WIDTH: 75px" width=75px color="red">出数は10万円単位</font></TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width="700px">
					<TR><TD width=16%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
						<TD width=12% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=40% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = GL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = GL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = GL_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = GL_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					<TD width=12% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD>
					<TD width=20% NOWRAP align="right"><font style="WIDTH: 75px" width=75px color="red">出数は10万円単位</font></TD></TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width="700px">
					<TR><TD width=16%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
						<TD width=12% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					<TD width=40% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = GL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = GL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = GL_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = GL_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD><TD width=12% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD>
						<TD width=20% NOWRAP align="right"><font style="WIDTH: 75px" width=75px color="red">出数は10万円単位</font></TD>
					</TR>
				</TABLE>			
<%	
		end select
%>	<!--見出し部-->
	<table WIDTH="700px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GL_TABLE_BORDERCOLOR %>" bordercolordark="<% = GL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td width="10%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
			<td width="20%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰ部門名称</font></td>
			<td width="10%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
			<td width="20%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰ名称</font></td>
			<td width="15%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">数量</font></td>
			<td width="10%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">売価</font></td>
			<td width="15%"align="center" bgcolor="<% = GL_TABLE_TITLE %>" nowrap><font color="white">金額</font></td>
		</tr>
	<%agintMenuCnt = ubound(agvalTblData,2)
	for apintidx = 0 to ubound(agvalTblData,2)%>		
		<tr height="17px">
			<td width="10%" height="20px"  align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblMenuBumonCD<%=apintidx%>" ><%=cfSetSpace(agvalTblData(0,apintIdx))%></label>
				<input type="hidden" name="hidBumonCD<%=apintidx%>"  value="<%=agvalTblData(0,apintIdx)%>">
			</td>
			<td width="20%" height="17px" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblMenuBumonNM<%=apintidx%>" ><%=cfSetSpace(agvalTblData(1,apintIdx))%></label>
			</td>
			<td width="10%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblMenuCD<%=apintidx%>" ><%=cfSetSpace(agvalTblData(2,apintIdx))%></label>
				<input type="hidden" name="hidMenuCD<%=apintidx%>"  value="<%=agvalTblData(2,apintIdx)%>">
			</td>
			<td width="20%" height="17px" align="left" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblMenuNM<%=apintidx%>" ><%=cfSetSpace(agvalTblData(3,apintIdx))%></label>
			</td>
			<td width="15%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afChange(<%=apintidx%>,lblBaika<%=apintidx%>,lblKingaku<%=apintidx%>);" maxlength=13 style="width:100%;height:20px;text-align:right" name="txtSuryo<%=apintIdx%>" value="<%=afSetsu(agvalTblData(4,apintIdx))%>"></input>
			</td>
			<td width="10%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblBaika<%=apintidx%>" ><%=cfChgKingaku(agvalTblData(5,apintIdx))%></label>
				<input type="hidden" name="hidBaika<%=apintidx%>"  value="<%=agvalTblData(5,apintIdx)%>">
			</td>
			<td width="15%" height="17px" align="right" bgcolor="<% = GL_TABLE_FIELD %>" nowrap>
				<label id="lblKingaku<%=apintidx%>" ><%=cfChgKingaku(ccur(agvalTblData(4,apintIdx))*ccur(agvalTblData(5,apintIdx)))%></label>
			</td>
		</tr>
	<%
	next%>
	</table>
	<INPUT type="hidden" name="selKensu" value=<% = agintHyojiKensu %>>				<!--表示件数-->
	<input type="hidden" name="selTenpo" value="<%=agintTenpo%>">					<!--店舗コード-->
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">				<!--企業コード-->
	<input type="hidden" name="selMenuBumon" value="<%=agintMenuBumonCd%>">			<!--ﾒﾆｭｰ部門コード-->
	<input type="hidden" name="hidMenuCnt" value="<%=agintMenuCnt%>">				<!--ページ件数-->
	<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">			<!--セッションID-->
	<INPUT TYPE="HIDDEN" NAME="hidSysDate" VALUE="<%=agstrSysDate%>" >				<!--作成日時-->
	<INPUT type="hidden" name="hidPhase">											<!--ﾌｪｲｽﾞ-->
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"	 value=<%=Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ  '-->
	<input type="hidden" name="selYoubi" value="<%=agintYoubi%>">
	<input type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">
	</form>
	<script language="javascript">
	<!--
		//フェイズ
		document.frmMeisai.hidPhase.value=1;
		
		function MovePage(xNum)
		{
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.hidPhase.value=1;		
			frmMeisai.hidRcdNumber.value=<%=agintHyojiKensu%> * (xNum - 2);
			frmMeisai.submit();
		}
	-->
	</script>
	</body>
	
	</html>
<%	
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "該当するデータはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
		case 2 
			apstrMsg = "企業マスタに必要なデータが存在しません"
		case 10 
			apstrMsg = "店舗ﾏｽﾀに必要なデータが存在しません"
		case 11
			apstrMsg = "店舗ﾒﾆｭｰ部門ﾏｽﾀに必要なデータが存在しません"
		case 12
			apstrMsg = "店舗ﾒﾆｭｰﾏｽﾀに必要なデータが存在しません"
		case 999
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form action="command.asp?hidCommandPhase=0" name="frmError" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub

sub asEndHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asEndHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2001/12/25 Ver 002 版数を002とする  by 宮城
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 2 
			apstrMsg = "入力データが存在しないため更新を行いませんでした。"
		case 3
			apstrMsg = "更新登録が正常に完了いたしましたので、<br>曜日別食材計算を実行して下さい。"
	end select
	'HTML作成
	
	%>	
	<body>
	<form action="command.asp?hidCommandPhase=0" name="frmCommit" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</form>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0';
	-->
	</script>	
	</html>
<%
end sub%>