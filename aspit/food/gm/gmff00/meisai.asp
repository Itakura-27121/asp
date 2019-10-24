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
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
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
function asSyoki()
{
	parent.fraCommand.kensakuimg.disabled=false;
	parent.fraCommand.afKensakuimg2();
}

//-->
</script>
<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintHyoujiKensu			'表示件数
	Dim agintTirasiSikibetuCdFrom	'ﾁﾗｼ識別番号(From)
	Dim agintTirasiSikibetuCdTo		'ﾁﾗｼ識別番号(To)
	Dim agstrTirasiNm				'ﾁﾗｼ名称
	Dim agintTirasiSetteiKbn		'ﾁﾗｼ設定区分
	Dim agintYear					'日付指定(年)
	Dim agintMonth					'日付指定(月)
	Dim agintDay					'日付指定(日)
	Dim agstrDate					'日付指定
	Dim agstrTaisyo					'選択対象名称(業態名or店舗名)
	Dim aglngTotalData				'データレコード数
	Dim agstrGetData()				'データ（配列）
	Dim agintResultData				'データ抽出結果
	Dim agintTirasiKbn				'ﾁﾗｼ区分
	Dim agstrUserID					'ユーザID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim agintPageSosu				'ページ総数
	Dim agintPage					'現在ページ
	Dim aglngRcdNum

	Dim agstrSelTaisyo
	
'定数宣言
	Const COL_GYOTAICD = 0
	Const COL_TAISYONM = 1
	Const COL_TIRASICD = 2
	Const COL_TIRASINM = 3
	Const COL_KAISHI = 4
	Const COL_SYURYO = 5
	Const COL_SYOHINSU = 6
	Const COL_TENPOCD = 7
	Const COL_TENPONM = 8
	Const COL_DATAKBN = 9
	Const COL_TIRASIKBN = 10
	Const COL_BUNRUI = 11
	
	'メイン
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾌｨｰﾙﾄﾞ設定
	agintHyoujiKensu = Request("selHyoujiKensuList")			'表示件数
	agintTirasiSikibetuCdFrom = Request("txtFrom")				'ﾁﾗｼ識別番号(From)
	agintTirasiSikibetuCdTo = Request("txtTo")					'ﾁﾗｼ識別番号(To)
	agstrTirasiNm = Request("txtTirasiNm")						'ﾁﾗｼ名称
	agintTirasiSetteiKbn = Request("hidTirasiSetteiKbn")		'ﾁﾗｼ設定区分
	agintYear = Trim(Request("txtYear"))
	agintMonth = Trim(Request("selMonth"))
	agintDay = Trim(Request("selDay"))
	agstrTaisyo = Request("selTaisyo")
	agstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("wk_ComCD")							'ログイン企業CD
	agstrSelTaisyo = request("selTaisyo")
	
	'フェイズ設定

	if not(afGetData()) then
		exit sub
	end if

	call asEdithtml

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 版数を001とする  by 田村
'*  更新履歴　: 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xIdx
Dim flg
Dim xSql0
Dim xSql1
Dim xSql2

'agstrGetData(9,xIdx):ﾃﾞｰﾀ区分	→　ｷｬﾝﾍﾟｰﾝが持っている区分(0:業態,1:店舗 販促ﾁﾗｼ部分のみ→2:全店が使用されているが、実際は2は使用しない ｷｬﾝﾍﾟｰﾝ部のみ使用)) popに引渡し
'agstrGetData(10,xIdx):ﾁﾗｼ設定区分　→　販促ﾁﾗｼが登録された区分(0:業態,1:店舗,2:全店) 明細表示先頭がｷｬﾝﾍﾟｰﾝ情報の時、販促ﾁﾗｼ情報を載せるため必要 meisai.asp内で使用

	if agintTirasiSikibetuCdFrom="" then
		agintTirasiSikibetuCdFrom=0
	end if
	if agintTirasiSikibetuCdTo="" then
		agintTirasiSikibetuCdTo=99999999
	end if
	
	agstrDate=Request("txtYear") & "/" & right("0" & Request("selMonth"),2) & "/" & right("0" & Request("selDay"),2)
	
	afGetData=false
	
	'■■■■■【ﾁﾗｼ設定区分】："業態"の場合
	if CStr(agintTirasiSetteiKbn) = "0" or CStr(agintTirasiSetteiKbn) = "3" then
	'業態販促ﾁﾗｼﾃﾞｰﾀ
		xSql0 = xSql0 & " select M_販促ﾁﾗｼ.業態CD,業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,0 as 商品設定数,0 as 店舗CD,'-' as 店舗名称,0 as ﾃﾞｰﾀ区分,0 as ﾁﾗｼ設定区分,0 as 販促区分 "
		xSql0 = xSql0 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD "
		xSql0 = xSql0 & "		from  M_販促ﾁﾗｼ "
		
		if CStr(agintTirasiSetteiKbn) = "3" then
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & "and 業態CD<>0 and 店舗CD=0 "
		else
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & "and 業態CD in (" & agstrSelTaisyo & ") and 店舗CD=0 "
		end if
		
		if agstrTirasiNm <> "" then
			xSql0 = xSql0 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql0 = xSql0 & " and 販促開始<='" & agstrDate & "' "
			xSql0 = xSql0 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql0 = xSql0 & "		)M_販促ﾁﾗｼ "
		xSql0 = xSql0 & " left join M_業態 on M_販促ﾁﾗｼ.企業CD=M_業態.企業CD and M_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
		xSql0 = xSql0 & " where M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql0 = xSql0 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_販促ﾁﾗｼ.業態CD,業態名称 "
	'業態ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ
		'業態
		xSql0 = xSql0 & " union "	
		xSql0 = xSql0 & " select M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,count(ﾒﾆｭｰCD)商品設定数 ,0 as 店舗CD,'-'as 店舗名称,0 as ﾃﾞｰﾀ区分,0 as ﾁﾗｼ設定区分,販促区分 "
		xSql0 = xSql0 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD  "
		xSql0 = xSql0 & "   		from  M_販促ﾁﾗｼ  "
		
		if CStr(agintTirasiSetteiKbn) = "3" then
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & "and 業態CD<>0 and 店舗CD=0 "
		else
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & " and 業態CD in (" & agstrSelTaisyo & ") and 店舗CD=0 "
		end if		
		
		if agstrTirasiNm <> "" then
			xSql0 = xSql0 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql0 = xSql0 & " and 販促開始<='" & agstrDate & "' "
			xSql0 = xSql0 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql0 = xSql0 & "		)M_販促ﾁﾗｼ "
		xSql0 = xSql0 & " inner join (select 企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,ﾒﾆｭｰCD,ｷｬﾝﾍﾟｰﾝ価格,販促区分 "
		xSql0 = xSql0 & "   			from M_ｷｬﾝﾍﾟｰﾝ   where 企業CD= " & aglngKigyoCd & "  and 店舗CD=0 "
		xSql0 = xSql0 & "				and not ｷｬﾝﾍﾟｰﾝ価格 is null "
		xSql0 = xSql0 & " 	)M_ｷｬﾝﾍﾟｰﾝ  "
		xSql0 = xSql0 & " on M_販促ﾁﾗｼ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xSql0 = xSql0 & " and M_販促ﾁﾗｼ.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
		xSql0 = xSql0 & " and M_販促ﾁﾗｼ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xSql0 = xSql0 & " left join M_業態 "
		xSql0 = xSql0 & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_業態.企業CD "
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=M_業態.業態CD "
		xSql0 = xSql0 & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql0 = xSql0 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,販促区分 "
		'店舗	
		xSql0 = xSql0 & " union "	
		xSql0 = xSql0 & " select M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,count(ﾒﾆｭｰCD)商品設定数 ,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,isnull(店舗名称,'-')as 店舗名称,1 as ﾃﾞｰﾀ区分,0 as ﾁﾗｼ設定区分,販促区分 "
		xSql0 = xSql0 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD "
		xSql0 = xSql0 & "   		from  M_販促ﾁﾗｼ  "
		
		if CStr(agintTirasiSetteiKbn) = "3" then
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & "and 業態CD<>0 and 店舗CD=0 "
		else
			xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd & " and 業態CD in (" & agstrSelTaisyo & ") and 店舗CD=0 "
		end if		
		
		if agstrTirasiNm <> "" then
			xSql0 = xSql0 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql0 = xSql0 & " and 販促開始<='" & agstrDate & "' "
			xSql0 = xSql0 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql0 = xSql0 & "		)M_販促ﾁﾗｼ "
		xSql0 = xSql0 & " inner join (select M_ｷｬﾝﾍﾟｰﾝ.企業CD,M_店舗.業態CD,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,ﾁﾗｼ識別番号,ﾒﾆｭｰCD,ｷｬﾝﾍﾟｰﾝ価格,店舗名称,販促区分 "
		xSql0 = xSql0 & "   			from M_ｷｬﾝﾍﾟｰﾝ "
		xSql0 = xSql0 & " left join M_店舗 "
		xSql0 = xSql0 & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_店舗.企業CD "
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=M_店舗.店舗CD "
		xSql0 = xSql0 & " where M_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD<>0 "
		xSql0 = xSql0 & " and not ｷｬﾝﾍﾟｰﾝ価格 is null "
		xSql0 = xSql0 & " 	)M_ｷｬﾝﾍﾟｰﾝ  "
		xSql0 = xSql0 & " on M_販促ﾁﾗｼ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xSql0 = xSql0 & " and M_販促ﾁﾗｼ.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
		xSql0 = xSql0 & " and M_販促ﾁﾗｼ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xSql0 = xSql0 & " left join M_業態 "
		xSql0 = xSql0 & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_業態.企業CD "
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=M_業態.業態CD "
		xSql0 = xSql0 & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql0 = xSql0 & " and not exists(select 企業CD,店舗CD,ﾒﾆｭｰCD "
		xSql0 = xSql0 & " from M_店舗未使用ﾒﾆｭｰ "
		xSql0 = xSql0 & " where 企業CD=" & aglngKigyoCd 
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.企業CD=企業CD "
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=店舗CD "
		xSql0 = xSql0 & " and M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=ﾒﾆｭｰCD) "
		xSql0 = xSql0 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,販促区分 "
		
		xStr = " select * from ( "
		xStr = xStr & xSql0
		xStr = xStr & " )M_販促ﾁﾗｼ order by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD "
	
	end if
	
	'■■■■■【ﾁﾗｼ設定区分】："店舗"の場合
	if CStr(agintTirasiSetteiKbn) = "1" or CStr(agintTirasiSetteiKbn) = "3" then	
	'店舗販促ﾁﾗｼﾃﾞｰﾀ
		xSql1 = xSql1 & " select 0 as 業態CD,'-' as 業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,0 as 商品設定数,M_販促ﾁﾗｼ.店舗CD,店舗名称,1 as ﾃﾞｰﾀ区分,1 as ﾁﾗｼ設定区分,0 as 販促区分 "
		xSql1 = xSql1 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD "
		xSql1 = xSql1 & "		from  M_販促ﾁﾗｼ  "
		
		if CStr(agintTirasiSetteiKbn) = "3" then
			xSql1 = xSql1 & " where 企業CD=" & aglngKigyoCd & " and 店舗CD<>0 "
		else
			xSql1 = xSql1 & " where 企業CD=" & aglngKigyoCd & " and 店舗CD in (" & agstrSelTaisyo & ")"
		end if	
		
		if agstrTirasiNm <> "" then
			xSql1 = xSql1 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql1 = xSql1 & " and 販促開始<='" & agstrDate & "' "
			xSql1 = xSql1 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql1 = xSql1 & "		)M_販促ﾁﾗｼ "
		xSql1 = xSql1 & "	left join M_店舗  "
		xSql1 = xSql1 & " on M_販促ﾁﾗｼ.企業CD=M_店舗.企業CD "
		xSql1 = xSql1 & " and M_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
		xSql1 = xSql1 & " where M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql1 = xSql1 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_販促ﾁﾗｼ.店舗CD,店舗名称 "
	'店舗ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ	
		xSql1 = xSql1 & " union "
		xSql1 = xSql1 & " select 0 as 業態CD,'-' as 業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,count(ﾒﾆｭｰCD)商品設定数,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,1 as ﾃﾞｰﾀ区分,1 as ﾁﾗｼ設定区分,販促区分 "
		xSql1 = xSql1 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD from  M_販促ﾁﾗｼ "
		
		if CStr(agintTirasiSetteiKbn) = "3" then
			xSql1 = xSql1 & " where 企業CD=" & aglngKigyoCd & " and 店舗CD<>0 "
		else
			xSql1 = xSql1 & " where 企業CD=" & aglngKigyoCd & " and 店舗CD in (" & agstrSelTaisyo & ")"
		end if	
		
		if agstrTirasiNm <> "" then
			xSql1 = xSql1 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql1 = xSql1 & " and 販促開始<='" & agstrDate & "' "
			xSql1 = xSql1 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql1 = xSql1 & "		)M_販促ﾁﾗｼ "
		xSql1 = xSql1 & " inner join (select 企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,ﾒﾆｭｰCD,ｷｬﾝﾍﾟｰﾝ価格,販促区分 "
		xSql1 = xSql1 & "   from M_ｷｬﾝﾍﾟｰﾝ   where 企業CD= " & aglngKigyoCd
		xSql1 = xSql1 & " and not ｷｬﾝﾍﾟｰﾝ価格 is null "
		xSql1 = xSql1 & " )M_ｷｬﾝﾍﾟｰﾝ  "
		xSql1 = xSql1 & " on M_販促ﾁﾗｼ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xSql1 = xSql1 & " and M_販促ﾁﾗｼ.店舗CD=M_ｷｬﾝﾍﾟｰﾝ.店舗CD "
		xSql1 = xSql1 & " and M_販促ﾁﾗｼ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xSql1 = xSql1 & " left join M_店舗 "
		xSql1 = xSql1 & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_店舗.企業CD "
		xSql1 = xSql1 & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=M_店舗.店舗CD  "
		xSql1 = xSql1 & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql1 = xSql1 & " and not exists(select 企業CD,店舗CD,ﾒﾆｭｰCD "
		xSql1 = xSql1 & " from M_店舗未使用ﾒﾆｭｰ "
		xSql1 = xSql1 & " where 企業CD=" & aglngKigyoCd 
		xSql1 = xSql1 & " and M_ｷｬﾝﾍﾟｰﾝ.企業CD=企業CD "
		xSql1 = xSql1 & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=店舗CD "
		xSql1 = xSql1 & " and M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=ﾒﾆｭｰCD) "
		xSql1 = xSql1 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,販促区分 "
		
		xStr = "select * from ( "
		xStr = xStr & xSql1
		xStr = xStr & " )M_販促ﾁﾗｼ order by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD "
		
	end if
	
	'■■■■■【ﾁﾗｼ設定区分】："全店"の場合
	if CStr(agintTirasiSetteiKbn) = "2" or CStr(agintTirasiSetteiKbn) = "3" then
	 '全店販促ﾁﾗｼﾃﾞｰﾀ
		xSql2 = xSql2 & " select M_販促ﾁﾗｼ.業態CD,isnull(業態名称,'-')as 業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,'-'商品設定数 ,M_販促ﾁﾗｼ.店舗CD,isnull(店舗名称,'-')as 店舗名称,2 as ﾃﾞｰﾀ区分,2 as ﾁﾗｼ設定区分,0 as 販促区分 "
		xSql2 = xSql2 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,店舗CD "
		xSql2 = xSql2 & "			from  M_販促ﾁﾗｼ "
		xSql2 = xSql2 & "				where 企業CD=" & aglngKigyoCd & " and 業態CD=0 and 店舗CD=0 "
		if agstrTirasiNm <> "" then
			xSql2 = xSql2 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql2 = xSql2 & " and 販促開始<='" & agstrDate & "' "
			xSql2 = xSql2 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql2 = xSql2 & "		)M_販促ﾁﾗｼ "
		xSql2 = xSql2 & " left join M_業態 "
		xSql2 = xSql2 & " on M_販促ﾁﾗｼ.企業CD=M_業態.企業CD "
		xSql2 = xSql2 & " and M_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
		xSql2 = xSql2 & " left join M_店舗 "
		xSql2 = xSql2 & " on M_販促ﾁﾗｼ.企業CD = M_店舗.企業CD "
		xSql2 = xSql2 & " and M_販促ﾁﾗｼ.店舗CD = M_店舗.店舗CD "
		xSql2 = xSql2 & " where M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
	'全店ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ	
		'業態
		xSql2 = xSql2 & " union "
		xSql2 = xSql2 & " select M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,count(ﾒﾆｭｰCD)商品設定数 ,0 as 店舗CD,'-' as 店舗名称,0 as ﾃﾞｰﾀ区分,2 as ﾁﾗｼ設定区分,販促区分 "
		xSql2 = xSql2 & " from (select M_販促ﾁﾗｼ.企業CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 "
		xSql2 = xSql2 & " 			from  M_販促ﾁﾗｼ "
		xSql2 = xSql2 & "				where 企業CD=" & aglngKigyoCd & " and 業態CD=0 and 店舗CD=0 "
		if agstrTirasiNm <> "" then
			xSql2 = xSql2 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql2 = xSql2 & " and 販促開始<='" & agstrDate & "' "
			xSql2 = xSql2 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql2 = xSql2 & "		)M_販促ﾁﾗｼ "
		xSql2 = xSql2 & " inner join (select 企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,ﾒﾆｭｰCD,ｷｬﾝﾍﾟｰﾝ価格,販促区分 "
		xSql2 = xSql2 & " 		from M_ｷｬﾝﾍﾟｰﾝ  "
		xSql2 = xSql2 & " 		 where 企業CD= " & aglngKigyoCd & " and 店舗CD=0 "
		xSql2 = xSql2 & "				and not ｷｬﾝﾍﾟｰﾝ価格 is null "
		xSql2 = xSql2 & " )M_ｷｬﾝﾍﾟｰﾝ   "
		xSql2 = xSql2 & " on M_販促ﾁﾗｼ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xSql2 = xSql2 & " and M_販促ﾁﾗｼ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xSql2 = xSql2 & " left join M_業態   "
		xSql2 = xSql2 & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_業態.企業CD "
		xSql2 = xSql2 & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=M_業態.業態CD "
		xSql2 = xSql2 & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql2 = xSql2 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 ,M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,販促区分 "
		'店舗
		xSql2 = xSql2 & " union "
		xSql2 = xSql2 & " select M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,count(ﾒﾆｭｰCD)商品設定数 ,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,1 as ﾃﾞｰﾀ区分,2 as ﾁﾗｼ設定区分,販促区分 "
		xSql2 = xSql2 & " from (select M_販促ﾁﾗｼ.企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了 "
		xSql2 = xSql2 & " 			from  M_販促ﾁﾗｼ "
		xSql2 = xSql2 & "				where 企業CD=" & aglngKigyoCd & " and 業態CD=0 and 店舗CD=0 "
		if agstrTirasiNm <> "" then
			xSql2 = xSql2 & " and ﾁﾗｼ名称 like '%" & agstrTirasiNm & "%'"
		end if
		if agintYear <> "" then
			xSql2 = xSql2 & " and 販促開始<='" & agstrDate & "' "
			xSql2 = xSql2 & " and (case when 販促終了 is not null then 販促終了 else '9999/99/99' end) >='" & agstrDate & "' "
		end if
		xSql2 = xSql2 & "		)M_販促ﾁﾗｼ "
		xSql2 = xSql2 & " inner join (select M_ｷｬﾝﾍﾟｰﾝ.企業CD,M_店舗.業態CD,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,ﾁﾗｼ識別番号,ﾒﾆｭｰCD,ｷｬﾝﾍﾟｰﾝ価格,販促区分 "
		xSql2 = xSql2 & " 		from M_ｷｬﾝﾍﾟｰﾝ  "
		xSql2 = xSql2 & "			left join M_店舗 "
		xSql2 = xSql2 & "	on M_ｷｬﾝﾍﾟｰﾝ.企業CD = M_店舗.企業CD "
		xSql2 = xSql2 & "	and M_ｷｬﾝﾍﾟｰﾝ.店舗CD = M_店舗.店舗CD "
		xSql2 = xSql2 & " 		 where M_ｷｬﾝﾍﾟｰﾝ.企業CD= " & aglngKigyoCd & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=0 "
		xSql2 = xSql2 & " and not ｷｬﾝﾍﾟｰﾝ価格 is null "
		xSql2 = xSql2 & " )M_ｷｬﾝﾍﾟｰﾝ   "
		xSql2 = xSql2 & " on M_販促ﾁﾗｼ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xSql2 = xSql2 & " and M_販促ﾁﾗｼ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
		xSql2 = xSql2 & " left join M_業態 "
		xSql2 = xSql2 & " on M_業態.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD  "			
		xSql2 = xSql2 & " and M_業態.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
		xSql2 = xSql2 & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 between " & agintTirasiSikibetuCdFrom & " and " & agintTirasiSikibetuCdTo
		xSql2 = xSql2 & " and not exists(select 企業CD,店舗CD,ﾒﾆｭｰCD "
		xSql2 = xSql2 & " from M_店舗未使用ﾒﾆｭｰ "
		xSql2 = xSql2 & " where 企業CD=" & aglngKigyoCd 
		xSql2 = xSql2 & " and M_ｷｬﾝﾍﾟｰﾝ.企業CD=企業CD "
		xSql2 = xSql2 & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=店舗CD "
		xSql2 = xSql2 & " and M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=ﾒﾆｭｰCD) "
		xSql2 = xSql2 & " group by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,ﾁﾗｼ名称,販促開始,販促終了,M_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,M_ｷｬﾝﾍﾟｰﾝ.業態CD,業態名称,販促区分 "
				
		xStr = "select * from ( "
		xStr = xStr & xSql2
		xStr = xStr & " )M_販促ﾁﾗｼ order by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD "
	end if
	
	'■■■■■【ﾁﾗｼ設定区分】："全て"の場合
	if CStr(agintTirasiSetteiKbn) = "3" then
	'業態販促ﾁﾗｼﾃﾞｰﾀ
		xStr = "select * from ( "
		xStr = xStr & xSql0 & " union " & xSql1 & " union " & xSql2 
		xStr = xStr & " )M_販促ﾁﾗｼ order by M_販促ﾁﾗｼ.ﾁﾗｼ識別番号,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD "
	end if

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrGetData,true)				
	
	select case agintResultData
		case SQL_DATA_NONE
		'データ無し処理
			call asDisplayMsg(3,0)
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asDisplayMsg(2,2)
			exit function
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
			call asDisplayMsg(99,0)
			exit function
	end select		

	afGetData=true

end function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xIdx
%>
<body>
	<% 
	'ページ判定処理
	select case agintResultData
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	
	
	agintPage=aglngRcdNum/CInt(agintHyoujiKensu)+1
	agintPageSosu=(aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu)
	
	if agintResultData <> BUTTON_NONE then	'前、次ボタン有無
		%>
		<table WIDTH="500px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
			<tr ALIGN="center">
				<td NOWRAP align="right" height="27px" valign="center">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> style="width:100% height=:100%" onclick="frmBeforedata.submit();">
				</td>
				<td width="360px" NOWRAP>
					<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件（
									<select name="selPage" style="HEIGHT: 22px; WIDTH: 40px" onchange="MovePage(this.value);">
									<% for xIdx=1 to agintPageSosu %>
										<% if (xIdx = cint(agintPage)) then %>
											<option value="<%=xIdx%>" selected><%=xIdx%></option>
										<%else%>
											<option value="<%=xIdx%>"><%=xIdx%></option>
										<% end if %>
									<% next	%>
									</select>
								 / <% = agintPageSosu %>ページ)</font>
							</td>
						</tr>
					</table>
				</td>
				<td NOWRAP align="left" height="27px" valign="center">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();">
				</td>
			</tr>
		</table>
		<%
	else
	%>
		<table WIDTH="360px" ALIGN="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="100%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"height="25px">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngTotalData %></strong></font>
					<font color="white">件（
						<select name="selPage" style="HEIGHT: 22px; WIDTH: 40px" onchange="MovePage(this.value);">
						<% for xIdx=1 to agintPageSosu %>
							<% if (xIdx = cint(agintPage)) then %>
								<option value="<%=xIdx%>" selected><%=xIdx%></option>
							<%else%>
								<option value="<%=xIdx%>"><%=xIdx%></option>
							<% end if %>
						<% next	%>
						</select>
					 / <% = agintPageSosu %>ページ)</font>
				</td>
			</tr>
		</table>
	<%
	end if	
	
	call asMeisaiHTML
	
		%>
	<!--戻るボタン用フォーム-->
	<form action="meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = agintTirasiSikibetuCdFrom %>">
		<input type="hidden" name="txtTo" value="<% = agintTirasiSikibetuCdTo %>">
		<input type="hidden" name="txtTirasiNm" value="<% = agstrTirasiNm %>">
		<input type="hidden" name="txtYear" value="<%=agintYear%>">
		<input type="hidden" name="selMonth" value="<%=agintMonth%>">
		<input type="hidden" name="selDay" value="<%=agintDay%>">
		<input type="hidden" name="hidTirasiSetteiKbn" value="<%=agintTirasiSetteiKbn%>">
		<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>"></form>
	<!--次ボタン用フォーム-->
	<form action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = agintTirasiSikibetuCdFrom %>">
		<input type="hidden" name="txtTo" value="<% = agintTirasiSikibetuCdTo %>">
		<input type="hidden" name="txtTirasiNm" value="<% = agstrTirasiNm %>">
		<input type="hidden" name="txtYear" value="<%=agintYear%>">
		<input type="hidden" name="selMonth" value="<%=agintMonth%>">
		<input type="hidden" name="selDay" value="<%=agintDay%>">
		<input type="hidden" name="hidTirasiSetteiKbn" value="<%=agintTirasiSetteiKbn%>">
		<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>"></form>
	<form action="meisai.asp" method="post" name="frmSelPagedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">		
		<input type="hidden" name="hidRcdNumber">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = agintTirasiSikibetuCdFrom %>">
		<input type="hidden" name="txtTo" value="<% = agintTirasiSikibetuCdTo %>">
		<input type="hidden" name="txtTirasiNm" value="<% = agstrTirasiNm %>">
		<input type="hidden" name="txtYear" value="<%=agintYear%>">
		<input type="hidden" name="selMonth" value="<%=agintMonth%>">
		<input type="hidden" name="selDay" value="<%=agintDay%>">
		<input type="hidden" name="hidTirasiSetteiKbn" value="<%=agintTirasiSetteiKbn%>">
		<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>"></form>
<script Language="JavaScript">
<!--

function MovePage(xNum)
{
	frmSelPagedata.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmSelPagedata.submit();
}

//-->
</script>

<%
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
'*  更新履歴　: 2007/11/07 Rev 7.11.7 版数を001とする  by 田村
'*  更新履歴　: 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xIdx
Dim apstrTirasiHani
Dim apstrBunrui
%>
	<table WIDTH="800px" height="22px" align="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
				<colgroup width="110px" height="22px"></colgroup>
				<colgroup width="90px" height="22px"></colgroup>
				<colgroup width="110px" height="22px"></colgroup>
				<colgroup width="290px" height="22px"></colgroup>
				<colgroup width="100px" height="22px"></colgroup>
				<colgroup width="100px" height="22px"></colgroup>
					
				<tr align="center">
					<td colspan="1" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾁﾗｼ識別番号</font>
					</td>
					<td colspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾁﾗｼ名称</font>
					</td>
					<td colspan="1" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｷｬﾝﾍﾟｰﾝ期間</font>
					</td>
					<td colspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾁﾗｼ設定対象</font>
					</td>
				</tr>
				<tr align="center">
					<td colspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類</font> 
					</td>
					<td colspan="1" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定対象CD</font>
					</td>
					<td colspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｷｬﾝﾍﾟｰﾝ商品設定対象</font>
					</td>
					<td colspan="1" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">商品設定数</font>
					</td>
				</tr>
			<% for xIdx = 0 to ubound(agstrGetData,2) 	%>
				<% 
					apstrBunrui = ""
					select case agstrGetData(COL_BUNRUI,xIdx)
					case "1"
						apstrBunrui = "キャンペーン"
					case "2"
						apstrBunrui = "引換"
					case "3"
						apstrBunrui = "契約"
					end select 
				%>
				<% if xIdx=0 then	%>
						<tr>
							<!-- ﾁﾗｼ識別番号 -->
							<td colspan="1" align="right" bgcolor="#FFEC8B">
								<input type="hidden" name="hidTirasiSikibetuCd" value="<%=agstrGetData(COL_TIRASICD,xIdx)%>">
								<%=agstrGetData(COL_TIRASICD,xIdx)%>
							</td>
							<!-- ﾁﾗｼ名称 -->
							<td colspan="2" align="left" bgcolor="#FFEC8B">
								<input type="hidden" name ="hidTirasiNm" value="<%=agstrGetData(COL_TIRASINM,xIdx)%>">
								<%=agstrGetData(COL_TIRASINM,xIdx)%>
							</td>
							<!-- ｷｬﾝﾍﾟｰﾝ期間 -->
							<td colspan="1" align="left" bgcolor="#FFEC8B">
								<% if cint(mid(agstrGetData(COL_SYURYO,xIdx),6,2))<>99 then	%>
									<% apstrTirasiHani=left(agstrGetData(COL_KAISHI,xIdx),4) & "年" & mid(agstrGetData(COL_KAISHI,xIdx),6,2) & "月" & right(agstrGetData(COL_KAISHI,xIdx),2) & "日～" & left(agstrGetData(COL_SYURYO,xIdx),4) & "年" & mid(agstrGetData(COL_SYURYO,xIdx),6,2) & "月" & right(agstrGetData(COL_SYURYO,xIdx),2) & "日"%>
								<% else	%>
									<% apstrTirasiHani=left(agstrGetData(COL_KAISHI,xIdx),4) & "年" & mid(agstrGetData(COL_KAISHI,xIdx),6,2) & "月" & right(agstrGetData(COL_KAISHI,xIdx),2) & "日～"%>
								<% end if	%>
									
								<% if clng(agstrGetData(COL_SYOHINSU,xIdx)<>0) then	%><%'明細部有(先頭がｷｬﾝﾍﾟｰﾝ情報の場合)%>
									<% select case agintTirasiSetteiKbn	%>
										<% case 0	%>
											<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','0','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
										<% case 1	%>
											<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','1','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
										<% case 2	%>
											全店
										<% case 3	%>
											<% select case agstrGetData(COL_TIRASIKBN,xIdx)	'ﾁﾗｼ設定区分	%>
												<% case 0	%>
													<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','0','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
												<% case 1	%>
													<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','1','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
												<% case 2	%>
													<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'0','-','2','',2,99);">
											<% end select	%>
									<% end select	%>
								<% else	%>
									<% if cint(agstrGetData(COL_DATAKBN,xIdx))=0 then	'業態%>
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
									<% else		'店舗%>
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
									<% end if	%>
								<% end if	%>
									<%=apstrTirasiHani%>
								</a>
							</td>
							<!-- ﾁﾗｼ設定対象 -->
							<td  colspan="2" align="left" bgcolor="#FFEC8B">
								<% select case agintTirasiSetteiKbn	%>
									<% case 0	%>
										<%=agstrGetData(COL_TAISYONM,xIdx)%>
									<% case 1	%>
										<%=agstrGetData(COL_TENPONM,xIdx)%>
									<% case 2	%>
										全店
									<% case 3	%>
										<% select case agstrGetData(COL_TIRASIKBN,xIdx)	'ﾁﾗｼ設定区分	%>
											<% case 0	%>
												<%=agstrGetData(COL_TAISYONM,xIdx)%>
											<% case 1	%>
												<%=agstrGetData(COL_TENPONM,xIdx)%>
											<% case 2	%>
												全店
										<% end select	%>
								<% end select	%>
							</td>
						</tr>
					<% if clng(agstrGetData(COL_SYOHINSU,xIdx)<>0) then	%><%'明細部%>
						<% if cint(agstrGetData(COL_DATAKBN,xIdx))=0 then	%><%'業態データ%>
								<tr>
									<!-- 分類 -->
									<td colspan="2" height="22px" bgcolor="<%=MASTER_TABLE_SUBFIELD%>" align="center">
										<font color="white"><%=apstrBunrui%></font>
									</td>
									<!-- 設定対象CD -->
									<td colspan="1" height="22px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_GYOTAICD,xIdx)%>
									</td>
									<!-- ｷｬﾝﾍﾟｰﾝ商品設定対象 -->
									<td colspan="2" height="22px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',1,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,<%=agstrGetData(COL_BUNRUI,xIdx)%>);">
											<%=agstrGetData(COL_TAISYONM,xIdx)%>
										</a>
									</td>
									<!-- 商品設定数 -->
									<td colspan="1" height="22px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_SYOHINSU,xIdx)%>
									</td>							
								</tr>
						<% else	%>
								<tr>
									<!-- 分類 -->
									<td colspan="2" bgcolor="<%=MASTER_TABLE_SUBFIELD%>" align="center">
										<font color="white"><%=apstrBunrui%></font>
									</td>
									<!-- 設定対象CD -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_TENPOCD,xIdx)%>
									</td>
									<!-- ｷｬﾝﾍﾟｰﾝ商品設定対象  -->
									<td colspan="2" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',1,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,<%=agstrGetData(COL_BUNRUI,xIdx)%>);">
											<%=agstrGetData(COL_TENPONM,xIdx)%>
										</a>
									</td>
									<!-- 商品設定数 -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_SYOHINSU,xIdx)%>
									</td>							
								</tr>
						<% end if	%>
					<% end if	%>
				<% else	%>	<%'xIdx>0時%>
						<% if cint(agstrGetData(COL_SYOHINSU,xIdx))=0 then	%><%'0=ﾁﾗｼﾃﾞｰﾀ表示の場合%>
							<tr>
								<!-- ﾁﾗｼ識別番号 -->
								<td colspan="1" align="right" bgcolor="#FFEC8B">
									<input type="hidden" name="hidTirasiSikibetuCd" value="<%=agstrGetData(COL_TIRASICD,xIdx)%>">
									<%=agstrGetData(COL_TIRASICD,xIdx)%>
								</td>
								<!-- ﾁﾗｼ名称 -->
								<td colspan="2" align="left" bgcolor="#FFEC8B">
									<input type="hidden" name ="hidTirasiNm" value="<%=agstrGetData(COL_TIRASINM,xIdx)%>">
									<%=agstrGetData(COL_TIRASINM,xIdx)%>
								</td>
								<!-- ｷｬﾝﾍﾟｰﾝ期間 -->
								<td colspan="1" align="left" bgcolor="#FFEC8B">
									<% if cint(mid(agstrGetData(COL_SYURYO,xIdx),6,2))<>99 then	%>
										<% apstrTirasiHani=left(agstrGetData(COL_KAISHI,xIdx),4) & "年" & mid(agstrGetData(COL_KAISHI,xIdx),6,2) & "月" & right(agstrGetData(COL_KAISHI,xIdx),2) & "日～" & left(agstrGetData(COL_SYURYO,xIdx),4) & "年" & mid(agstrGetData(COL_SYURYO,xIdx),6,2) & "月" & right(agstrGetData(COL_SYURYO,xIdx),2) & "日"%>
									<% else	%>
										<% apstrTirasiHani=left(agstrGetData(COL_KAISHI,xIdx),4) & "年" & mid(agstrGetData(COL_KAISHI,xIdx),6,2) & "月" & right(agstrGetData(COL_KAISHI,xIdx),2) & "日～"%>
									<% end if	%>
									<% if agstrGetData(COL_GYOTAICD,xIdx)<>"0" then	'業態%>
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
									<% else		'店舗%>
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',0,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,99);">
									<% end if	%>
										<%=apstrTirasiHani%>
									</a>
								</td>
								<!-- ﾁﾗｼ設定対象 -->
								<td colspan="2" align="left" bgcolor="#FFEC8B">
									<% select case agintTirasiSetteiKbn	%>
										<% case 0	%>
											<%=agstrGetData(COL_TAISYONM,xIdx)%>
										<% case 1	%>
											<%=agstrGetData(COL_TENPONM,xIdx)%>
										<% case 2	%>
											全店
										<% case 3	%>
											<% if (cint(agstrGetData(COL_GYOTAICD,xIdx))=0) and (cint(agstrGetData(COL_TENPOCD,xIdx))=0) then	%>
												全店
											<% else	%>
												<% if cint(agstrGetData(COL_GYOTAICD,xIdx))=0 then	%>
													<%=agstrGetData(COL_TENPONM,xIdx)%>
												<% else	%>
													<%=agstrGetData(COL_TAISYONM,xIdx)%>
												<% end if	%>
											<% end if	%>
									<% end select	%>
								</td>
							</tr>

					<% else	%><%'明細部ﾃﾞｰﾀ%>
						<% if cint(agstrGetData(COL_DATAKBN,xIdx))=0 then	%><%'業態データ%>

								<tr>
									<!-- 分類 -->
									<td colspan="2" bgcolor="<%=MASTER_TABLE_SUBFIELD%>" align="center">
										<font color="white"><%=apstrBunrui%></font>
									</td>
									<!-- 設定対象CD -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_GYOTAICD,xIdx)%>
									</td>
									<!-- ｷｬﾝﾍﾟｰﾝ商品設定対象 -->
									<td colspan="2" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',1,'<%=agstrGetData(COL_GYOTAICD,xIdx)%>','<%=agstrGetData(COL_TAISYONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,<%=agstrGetData(COL_BUNRUI,xIdx)%>);">		
											<%=agstrGetData(1,xIdx)%>
										</a>
									</td>
									<!-- 商品設定数 -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_SYOHINSU,xIdx)%>
									</td>							
								</tr>
								
						<% else	%><%'店舗データ%>

								<tr>
									<!-- 分類 -->
									<td colspan="2" bgcolor="<%=MASTER_TABLE_SUBFIELD%>" align="center">
										<font color="white"><%=apstrBunrui%></font>
									</td>
									<!-- 設定対象CD -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_TENPOCD,xIdx)%>
									</td>
									<!-- ｷｬﾝﾍﾟｰﾝ商品設定対象 -->
									<td colspan="2" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<a href="javascript:parent.fraCommand.asOpenSubWin(0,'<%=agstrGetData(COL_TIRASICD,xIdx)%>','<%=apstrTirasiHani%>','<%=agstrGetData(COL_TIRASINM,xIdx)%>',1,'<%=agstrGetData(COL_TENPOCD,xIdx)%>','<%=agstrGetData(COL_TENPONM,xIdx)%>','<%=agstrGetData(COL_DATAKBN,xIdx)%>','',<%=agstrGetData(COL_TIRASIKBN,xIdx)%>,<%=agstrGetData(COL_BUNRUI,xIdx)%>);">			
											<%=agstrGetData(COL_TENPONM,xIdx)%>
										</a>
									</td>
									<!-- 商品設定数 -->
									<td colspan="1" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
										<%=agstrGetData(COL_SYOHINSU,xIdx)%>
									</td>							
								</tr>
						<% end if	%>
					<% end if	%>
				<% end if	%>

			<% next	%>
		</form>
	</table>
</body>
<script Language="JavaScript">
<!--

function MovePage(xNum)
{
	frmSelPagedata.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmSelPagedata.submit();
}

asSyoki()
//-->
</script>
	</html>

<%
end sub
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
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	select case apintMsgCd
		
	case 2
		apstrMsg = "ユーザによりデータが削除されています。"	
	case 3
		apstrMsg = "検索データはありませんでした"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	select case apintMsgCd2
	case 0
		apstrMsg2 =""
	case 2
		apstrMsg2 ="検索をやり直してください。"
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
				</center></td></tr>
		</table>
	</body>
<script Language="JavaScript">
<!--
asSyoki()
//-->
</script>
	</html>
	<% 

End sub
%>

