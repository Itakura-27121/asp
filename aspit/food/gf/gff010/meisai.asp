<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?f?[?^?I?o?^?E?i???E???o
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*  　　　　　	 : 2002/04/03 Ver 002 集計科目の小計を表示する  by 田代
'*        　	 : 2008/08/20 Rev 8.8.20 対象科目1件の場合にJSエラーが発生するバグ修正 by M.Iiduka
'*               : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var saveColNum
var saveSyukeiIdx

function CommandRedraw()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}
function CommandRedrawDes()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=5";
}

function afInitDisp()
{
	var i = 0;
	var n = document.frmMeisai.hidintCnt.value;	
	var j = 0;
	var difDate = document.frmMeisai.hidDifDate.value;
	
	while(j < parseInt(difDate) + 1){
		i = 0;
		while(i < n)
		{
			afGoukei(i,false,j,true);
			i++;
		}
		j++;
	}

	if(apintInputType==2 && difDate > 0){
		parent.fraList.frmMeisai.txtYosan0[0].focus();
		parent.fraList.frmMeisai.txtYosan0[0].select();
	} else {
		parent.fraList.frmMeisai.txtYosan0.focus();
		parent.fraList.frmMeisai.txtYosan0.select();
	}
}

//更新前エラーチェック
function afChk()
{
	var xObject;
	var i = 0;
	var n = document.frmMeisai.hidintCnt.value;
	var difDate = document.frmMeisai.hidDifDate.value;
	var j = 0;
	
	while(j < parseInt(difDate) + 1){
		i = 0;
		while(i < n)
		{
			if(afGoukei(i,true, j,true)==false){
			    // チェックエラー時は、afIsNumericでフォーカスを当てている
			    return false;
			    break;
			}
			i++;
		}
		j++;
	}

	if ((parent.fraList.frmMeisai.hidFlg.value==1)==true)
	{
		if (confirm("登録しますか?")==false){
			parent.fraList.frmMeisai.hidFlg.value=0;
			return false;
	    }
	}else{
		if (confirm("更新しますか?")==false){return false;}
	}
	return true;
}

//合計の計算
function afGoukei(xindex,aplngMsgFlg,xColIdx,xContinue)
{	
	var difDate = document.frmMeisai.hidDifDate.value;

	if(apintInputType==2 && difDate > 0)
	{
		var xObject =  frmMeisai.elements['txtYosan' + xindex][xColIdx];
		var xGou = frmMeisai.hidYosanG[xColIdx].value;
		var xPvalue = frmMeisai.elements['hidYosan' + xindex][xColIdx].value;
		var xValue = frmMeisai.elements['txtYosan' + xindex][xColIdx].value;
		var xSyuukei;
		var xSyuukeiIdx;
		
		if (xContinue) {
			// 複数行時、集計科目用項目の配列番号を取得(画面オープン時)
			if (eval(apstrSyuukeiCd[xindex]) >= 0){
				if(apstrSyuukeiCd[xindex] > 0){
					saveSyukeiIdx = saveSyukeiIdx - 1;
				}
				
				if(saveColNum == xColIdx && saveSyukeiIdx != apstrSyuukeiCd[xindex]){
					if(xColIdx > 0){
						// 2列目以降
						xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1)) + parseInt(xColIdx);
					} else {
						// 1列目
						xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1));
					}
				} else {
					if(xColIdx > 0){
						// 2列目以降
						xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1)) + parseInt(xColIdx);
					} else {
						// 1列目
						xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1));
					}
				}
				saveColNum = xColIdx;
				saveSyukeiIdx = apstrSyuukeiCd[xindex];
			}
		} else {
			// 値変更時(処理対象1件)
			if(apstrSyuukeiCd[xindex] >= 0){
				xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1)) + parseInt(xColIdx);
			} else {
				xSyuukeiIdx = (apstrSyuukeiCd[xindex]*(parseInt(difDate)+1));
			}
		}
		
		xGou = eval(xGou) - eval(xPvalue);
		if (eval(apstrSyuukeiCd[xindex]) >= 0){
			if (frmMeisai.hidintCnt.value == 1 && frmMeisai.hidSyuukeiKamokuCd.value==0){
				xSyuukei = eval(frmMeisai.hidSyuukei.value) - eval(xPvalue);
			}else{
				xSyuukei = eval(frmMeisai.hidSyuukei[xSyuukeiIdx].value) - eval(xPvalue);
		    }
		}

		//数値属性チェック
		if(afIsNumeric(frmMeisai.elements['txtYosan' + xindex][xColIdx],9,0,false,aplngMsgFlg) == false){return false;}
			     
		xGou = eval(xGou) + eval(xObject.value);

		if (eval(apstrSyuukeiCd[xindex]) >= 0){
		    xSyuukei = xSyuukei + eval(xObject.value);
		    if (frmMeisai.hidintCnt.value == 1 && frmMeisai.hidSyuukeiKamokuCd.value==0){
		    	frmMeisai.hidSyuukei.value = xSyuukei;
		    }else{
				frmMeisai.hidSyuukei[xSyuukeiIdx].value = xSyuukei;
				lblSyuukei[xSyuukeiIdx].innerHTML = cfChgNumToStr(xSyuukei);
			}
		}

		frmMeisai.elements['hidYosan' + xindex][xColIdx].value = xObject.value;	//予算(隠し)
				
		xObject.value = cfChgNumToStr(xObject.value);
		frmMeisai.elements['txtYosan' + xindex][xColIdx].value = xObject.value;	//予算(カンマ編集)
				
		frmMeisai.hidYosanG[xColIdx].value = xGou;				                //合計値(隠し)
		xGou = cfChgNumToStr(xGou);
		lblGoukei[xColIdx].innerHTML = xGou;								    //合計値(カンマ編集)
		
	} else { 
		var xObject =  frmMeisai.elements['txtYosan' + xindex];
		var xGou = frmMeisai.hidYosanG.value;
		var xPvalue = frmMeisai.elements['hidYosan' + xindex].value;
		var xValue = frmMeisai.elements['txtYosan' + xindex].value;
		var xSyuukei;

		xGou = eval(xGou) - eval(xPvalue);
		if (eval(apstrSyuukeiCd[xindex]) >= 0){
			if (frmMeisai.hidintCnt.value == 1 && frmMeisai.hidSyuukeiKamokuCd.value==0){
				xSyuukei = eval(frmMeisai.hidSyuukei.value) - eval(xPvalue);
			}else{
				xSyuukei = eval(frmMeisai.hidSyuukei[apstrSyuukeiCd[xindex]].value) - eval(xPvalue);
		    }
		}

		//数値属性チェック
		if(afIsNumeric(frmMeisai.elements['txtYosan' + xindex],9,0,false,aplngMsgFlg) == false){return false;}
		     
		xGou = eval(xGou) + eval(xObject.value);
		if (eval(apstrSyuukeiCd[xindex]) >= 0){
		    xSyuukei = xSyuukei + eval(xObject.value);
		    if (frmMeisai.hidintCnt.value == 1 && frmMeisai.hidSyuukeiKamokuCd.value==0){
		    	frmMeisai.hidSyuukei.value = xSyuukei;
		    }else{
				frmMeisai.hidSyuukei[apstrSyuukeiCd[xindex]].value = xSyuukei;
				lblSyuukei[apstrSyuukeiCd[xindex]].innerHTML = cfChgNumToStr(xSyuukei);
			}
		}

		frmMeisai.elements['hidYosan' + xindex].value = xObject.value;	//予算(隠し)
			
		xObject.value = cfChgNumToStr(xObject.value);
		frmMeisai.elements['txtYosan' + xindex].value = xObject.value;	//予算(カンマ編集)
			
		frmMeisai.hidYosanG.value = xGou;				                //合計値(隠し)
		xGou = cfChgNumToStr(xGou);
		lblGoukei.innerHTML = xGou;								        //合計値(カンマ編集)	
	}
	return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数

    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false && apblnMsgFlg == true){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }
    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}
//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

function afKingakuBGColorChange(xindex,xColCnt,xColidx)
{
	// DBの値と入力された値が異なる場合、背景色を変更する
	if(apintInputType==2 && xColCnt > 0){
		var inputKingaku = document.frmMeisai.elements['txtYosan' + xindex][xColidx].value;
		var hiddenKingaku = document.frmMeisai.elements['hidYosanDB' + xindex][xColidx].value;
	
		if(inputKingaku != hiddenKingaku){
			document.frmMeisai.elements['txtYosan' + xindex][xColidx].style.backgroundColor = "#ffcc33";
		} else {
			document.frmMeisai.elements['txtYosan' + xindex][xColidx].style.backgroundColor = "";
		}
	} else {
		var inputKingaku = document.frmMeisai.elements['txtYosan' + xindex].value;
		var hiddenKingaku = document.frmMeisai.elements['hidYosanDB' + xindex].value;
	
		if(inputKingaku != hiddenKingaku){
			document.frmMeisai.elements['txtYosan' + xindex].style.backgroundColor = "#ffcc33";
		} else {
			document.frmMeisai.elements['txtYosan' + xindex].style.backgroundColor = "";
		}
	}
}

-->
</script>
	<%	
	call cfFormatNumber				'カンマフォーマット
	
	Dim aglngKigyoCd		'企業CD
	Dim agintTenpo		    '選択店舗CD
	Dim agstrDate		    '選択対象年月
	Dim agintKbn		    '本・支店区分
	Dim agstrYosanDate()    '検索結果の格納
	Dim agintCnt		    '検索データ数
	Dim apinterror
	Dim agstrSql            'SQL
	Dim agstrSysDate        'システム日付
	Dim agstrSessionID      'セッションID
	Dim aglngKoushinDate()  '
	Dim apintKSFlg
	Dim apintMFlg
	Dim apintSearch
	Dim agintCdDate()
	Dim agintCdCnt
	Dim agintSerFlg
	Dim agintKamokuKbn		'科目区分(1=経費科目,2=原価科目)
	
	Dim agintInputCondition '入力条件
	Dim agintCopyCondition  '複写条件
	Dim agstrCopyDateF      '複写先対象年月(FROM)
	Dim agstrCopyDateT      '複写先対象年月(TO)
	Dim agintDifDate        '複写範囲月数
	
	
	'取得データインデックス
	Const COLIDX_KAMOKU_CD = 0      '科目CD
	Const COLIDX_KAMOKU_NM = 1      '科目名称
	Const COLIDX_SYUUKEI_CD = 2     '集計科目CD
	Const COLIDX_SYUUKEI_NM = 3     '集計科目名称
	Const COLIDX_KINGAKU = 4        '予算金額
	Const COLIDX_ZENNENDOGETSU = 6  '前年同月
	Const COLIDX_KAKO12 = 7         '過去12ヶ月
	Const COLIDX_NENGETU = 8        '年月
	Const COLIDX_KEIHIEXISTFLG = 9  '経費予算存在ﾌﾗｸﾞ
	Const COLIDX_GETITEMCNT = 10    '取得項目数
	
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メインフロー
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apintidx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if request("hidPhase") = 0 then
		'//////////////////////////検索//////////////////////	
		for apintidx = 0 to 2
			select case apintidx
			case 0		'検索条件取得
				apinterror = afGetJyouken
			case 1		'検索結果格納
				apinterror = afSetData
			case 2		'検索結果表示
				call asSetHTML
			end	select		
			if apintError <> SQL_SUCCESS then
				call asHTML(apintError,0,0)
				Exit Sub
			end if	
		next
	else
		'//////////////////////////更新//////////////////////
		for apintidx = 0 to 2
			select case apintidx
			case 0		'更新データ取得
				call asGetKoushin
			case 1		'既存データ削除
				apinterror = afDelete
			case 2		'更新登録
				if not(cfConnectDatabase) then		'データベース接続
					call asHTML(50,0,0)		'接続エラー
					exit sub
				end if
	
				objConn.BeginTrans					'ﾄﾗﾝｻﾞｸｼｮﾝ
				
				if apintKSFlg = 1 then				'既存データの削除
					apinterror = afShinki
					if apintError <> SQL_SUCCESS then
						call asHTML(apintError,0,0)
						Exit Sub
					end if
					apintMFlg = 1
				else
					apintMFlg = 0
				end if 					
				apinterror = afKoushin				 'データ登録
						
			end	select
			if apintError <> SQL_SUCCESS then
				call asHTML(apintError,0,0)
				Exit Sub
			end if	
		next
		objConn.CommitTrans							'ｺﾐｯﾄ
		call cfCloseDatabase						'接続解除
		if request("hidFlg") = 0 then
			
			'条件=入力時
			call asHTML(0,agstrDate,request("hidCopyF"))			'通常更新
		
		
		else
			call asHTML(10,agstrDate,request("hidDate"))			'複写更新
		end if
	end if
end sub

function afKoushin
'************************************************************************
'*  関数名　　: afKoushin
'*  版数　　　: 001
'*  機能概要　: データの更新登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apintidx
    Dim apintFlg
	
	afKoushin  = SQL_SUCCESS
	for apintidx = 0 to ubound(aglngKoushinDate,2)
		agstrSql = "insert into F_経費予算F (企業CD,店舗CD,年月,科目CD,予算金額," _
				 & "ﾕｰｻﾞID,更新日付) VALUES (" & aglngKoushinDate(0,apintidx) & "," & aglngKoushinDate(1,apintidx) & ",'" & aglngKoushinDate(2,apintidx) & "'," _
				 & "" & aglngKoushinDate(3,apintidx) & "," & aglngKoushinDate(4,apintidx) & "," _
				 & "'" & aglngKoushinDate(5,apintidx) & "','" & aglngKoushinDate(6,apintidx) & "')"
	
		select case cfExecSql(agstrSql)
		case false
			'エラー
			Call csOutputLogTxt(Err.Number, "afKoushin(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
			afKoushin = SQL_NG
			exit for
		case true 
			afKoushin  = SQL_SUCCESS	
		end select
	next

end function

function afShinki
'************************************************************************
'*  関数名　　: afShinki
'*  版数　　　: 001
'*  機能概要　: 既存データの削除(登録時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
	Dim agstrSerNen
	Dim agintIdx
	
	if agintDifDate <> 0 then
		for agintIdx = 0 to agintDifDate
			if agstrSerNen <> "" then
				agstrSerNen = agstrSerNen & " OR "
			end if
			agstrSerNen = agstrSerNen & "F_経費予算F.年月 = '" &  request("hidNendo").Item(agintIdx+1) & "'"
		next 
	else
		if agintInputCondition = 1 then
			'入力条件="入力"時、年月対象は「対象日」
			agstrSerNen = "F_経費予算F.年月 = '" &  agstrDate & "'"
		else
			'入力条件="入力"時、年月対象は「対象日」
			agstrSerNen = agstrSerNen & "F_経費予算F.年月 = '" &  request("hidNendo").Item(agintIdx+1) & "'"
		end if
	end if

	agstrSql ="delete F_経費予算F from F_経費予算F LEFT JOIN M_科目 ON " & _
				"F_経費予算F.企業CD = M_科目.企業CD " & _
				"AND F_経費予算F.科目CD = M_科目.科目CD " & _ 
				"where F_経費予算F.企業CD = " &  aglngKigyocd & " " & _
				"AND F_経費予算F.店舗CD = " & agintTenpo & " " & _
				"AND (" & agstrSerNen & ")" & _
				"AND M_科目.経費区分 = " & agintKamokuKbn

	select case cfExecSql(agstrSql)
	case false
		'エラー
		Call csOutputLogTxt(Err.Number, "afShinki(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
		afShinki = SQL_NG
		exit function
	case true 
		afShinki  = SQL_SUCCESS
	end select
end function

function  afDelete
'************************************************************************
'*  関数名　　: afDelete
'*  版数　　　: 001
'*  機能概要　: メインフロー
'*  引数　　　: 既存データの検索(登録時)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
    Dim apintSerCnt
    Dim apintSerData()
    Dim agstrSerNen
    Dim agintIdx

	agstrSerNen = ""
	if agintDifDate <> 0 then
		for agintIdx = 0 to agintDifDate
			if agstrSerNen <> "" then
				agstrSerNen = agstrSerNen & " OR "
			end if
			agstrSerNen = agstrSerNen & "年月 = '" &  request("hidNendo").Item(agintIdx+1) & "'"
		next
	else
		if agintInputCondition = 1 then
			'入力条件="入力"時、年月対象は「対象日」
			agstrSerNen = "年月 = '" &  agstrDate & "'"
		else
			'入力条件="入力"時、年月対象は「対象日」
			agstrSerNen = "年月 = '" &  request("hidNendo").Item(1) & "'"
		end if
	end if
	
	agstrSql = "select 企業CD from F_経費予算F where 企業CD = " &  aglngKigyoCd & " " & _
	     		   "AND 店舗CD = " & agintTenpo & " AND (" & agstrSerNen & ")"

	select case cfMkArraySearchData(agstrSql,apintSerCnt,apintSerData,True)	'検索データの取得
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afDelete(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
		afDelete = SQL_NG
	case SQL_DATA_NONE
		apintKSFlg = 0
	case SQL_SUCCESS 	
		apintKSFlg = 1
	end select
	afDelete = SQL_SUCCESS

end function

Sub asGetKoushin
'************************************************************************
'*  関数名　　: asGetKoushin
'*  版数　　　: 001
'*  機能概要　: 更新条件取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
    Dim apintcnt
    Dim apintidx
    Dim apintYear
    Dim apintMonth
    Dim xItemIdx
    Dim xCnt

	agstrSysDate = cfSetdatetime()				'更新日付
	agstrSessionID = Session("LogonID")			'セッションID
	aglngKigyoCd = request("hidKigyo")			'企業CD
	agintTenpo = request("hidTenpo")			'店舗CD
	agstrDate = request("hidDate")				'対象日付
	apintcnt = request("hidintCnt")
	agintKamokuKbn = request("hidKamokuKbn")
	
	if request("hidFlg") = 1 then				'複写更新
		apintYear = request("selectedTY")
		apintMonth = "00" & cstr(request("selectedTM"))
		agstrDate = apintYear & "/" & right(apintMonth,2)
	end if

	'条件を取得する
	agintInputCondition = request("hidInputCondition")
	agintDifDate = request("hidDifDate")
	agstrCopyDateF = request("hidCopyF")
	
	if agintDifDate <> 0 then
		redim preserve aglngKoushinDate(6,apintcnt*(agintDifDate+1)-1)
		'科目CDを設定
		for apintidx = 0 to apintcnt-1
			aglngKoushinDate(0,apintidx) = aglngKigyoCd
			aglngKoushinDate(1,apintidx) = agintTenpo
			aglngKoushinDate(2,apintidx) = request("hidNendo").Item(1)
			aglngKoushinDate(3,apintidx) = request("hidKamokuCd" & apintidx & "")
			aglngKoushinDate(4,apintidx) = clng(request("txtYosan" & apintidx).Item(1))
			aglngKoushinDate(5,apintidx) = agstrSessionID
			aglngKoushinDate(6,apintidx) = agstrSysDate
		next
		
		'2列目以降を設定
		xCnt = 0
		for xItemIdx = 1 to agintDifDate
			for apintidx = 0 to apintcnt-1
				aglngKoushinDate(0,apintidx+apintcnt+xCnt) = aglngKigyoCd
				aglngKoushinDate(1,apintidx+apintcnt+xCnt) = agintTenpo
				aglngKoushinDate(2,apintidx+apintcnt+xCnt) = request("hidNendo").Item(xItemIdx+1)
				aglngKoushinDate(3,apintidx+apintcnt+xCnt) = request("hidKamokuCd" & apintidx & "")
				aglngKoushinDate(4,apintidx+apintcnt+xCnt) = clng(request("txtYosan" & apintidx).Item(xItemIdx+1))
				aglngKoushinDate(5,apintidx+apintcnt+xCnt) = agstrSessionID
				aglngKoushinDate(6,apintidx+apintcnt+xCnt) = agstrSysDate
			next
			xCnt = xCnt + apintcnt
		next
	else
		redim preserve aglngKoushinDate(6,apintcnt-1)
		for apintidx = 0 to apintcnt-1
			aglngKoushinDate(0,apintidx) = aglngKigyoCd
			aglngKoushinDate(1,apintidx) = agintTenpo
			
			'入力条件が"複写"の場合、年月は複写先(FROM)を設定
			if agintInputCondition = 1 then
				aglngKoushinDate(2,apintidx) = agstrDate
			else
				aglngKoushinDate(2,apintidx) = agstrCopyDateF
			end if
			
			aglngKoushinDate(3,apintidx) = request("hidKamokuCd" & apintidx & "")
			aglngKoushinDate(4,apintidx) = clng(request("txtYosan" & apintidx & ""))
			aglngKoushinDate(5,apintidx) = agstrSessionID
			aglngKoushinDate(6,apintidx) = agstrSysDate
		next
	end if

end sub

function afGetJyouken
'************************************************************************
'*  関数名　　: afGetJyouken
'*  版数　　　: 001
'*  機能概要　: 検索条件取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
	Dim apstrMonth
	Dim apstrYear
	Dim apstrCopyYearF
	Dim apstrCopyMonthF
	Dim apstrCopyYearT
	Dim apstrCopyMonthT
	
	aglngKigyoCd = request("hidKigyoCd")
	agintKbn = request("hidkbn")
	
	agintKamokuKbn = request("radKamokuKbn")
	
	if agintkbn = 1 then  '本部
		agintTenpo = request("selTenpo")
	else				  '店舗
		agintTenpo = request("hidTenpoData")
	end if
	apstrMonth = request("Taisyo_Month")
	apstrYear = request("Taisyo_Year")
	agstrDate = apstrYear & "/" & apstrMonth
	
	agintInputCondition = request("radInputCondition")
	
	'入力条件="入力"の場合、複写条件の初期値0とする
	if agintInputCondition = 1 then
		agintCopyCondition = 0
	else 
		agintCopyCondition = request("radCopyCondition")
	end if
	
	'入力条件="複写"時、複写先(FROM/TO)を設定
	if agintInputCondition = "2" then
		apstrCopyYearF = request("Copy_YearF")
		apstrCopyMonthF = request("Copy_MonthF")
		agstrCopyDateF = apstrCopyYearF & "/" & apstrCopyMonthF
	
		apstrCopyYearT = request("Copy_YearT")
		apstrCopyMonthT = request("Copy_MonthT")
		agstrCopyDateT = apstrCopyYearT & "/" & apstrCopyMonthT
	end if
	
	'入力条件="複写"かつ複写条件="前年同月"時、複写先を初期化
	if agintInputCondition = "2" and agintCopyCondition = 2 then
		agstrDate = ""
	end if
	
	'複写範囲を取得
	if agintInputCondition = "1" then
		agintDifDate = 0
	else
		'複写先範囲の間隔を算出
		agintDifDate = DateDiff("m", agstrCopyDateF & "/01", agstrCopyDateT & "/01")
	end if
	
	afGetJyouken = SQL_SUCCESS

end function

function afSetData
'************************************************************************
'*  関数名　　: afSetData
'*  版数　　　: 001
'*  機能概要　: 検索条件格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2002/04/03 Ver 002 ストアドを使用するよう変更  by 田代
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
    Dim aplngIdx
    Dim aplngSyuukeiKamokuCnt
    Dim aplngSyuukeiKamokuCd_Sv     '集計科目CD
    
	Dim xLastYearCopySta	'前年同月度複写月(FROM)
	Dim xLastYearCopyEnd    '前年同月度複写月(TO)
	Dim xKisyuSta			'期首日
	Dim xKisyuEnd			'期末
	Dim xLastYearF			'前年同月度開始日
	Dim xLastYearT			'前年同月度終了日
	Dim xLastTaisyobi		'前年同月度
	Dim xGetData()			'取得データ格納配列
	Dim xTempArr()  
	Dim xTempDate
	Dim xLastYearGetudo		'前年同月月度
	Dim xNendo				'前年年度
	
	'初期化
	if agintInputCondition = 2 then
		xLastTaisyobi = ""
		xKisyuSta = ""
		xKisyuEnd = ""
		xLastYearF = ""
		xLastYearT = ""
		xLastYearCopySta = ""
		xLastYearCopyEnd = ""
		
		'入力条件="複写"の場合に、複写先の前年度を取得する
		if agintCopyCondition = 2 then
			xLastYearCopySta = request("Copy_YearF") -1 & "/" & request("Copy_MonthF")
			xLastYearCopyEnd = request("Copy_YearT") -1 & "/" & request("Copy_MonthT")
		end if
	else
		xLastYearCopySta = ""
		xLastYearCopyEnd = ""
		
		'期首日を取得する
		'決算月・決算日を抽出
		agstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,締日 FROM M_企業" & _
				   " WHERE 企業CD=" & aglngKigyoCd
		select case cfMkArraySearchData(agstrSql,agintCnt,xGetData,true)
		case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afSetData(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
			afSetData = SQL_NG
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			afSetData = 1
			exit function
		case SQL_SUCCESS
		end select
		
		xTempDate = cdate(agstrDate)
		
		'前年の月度取得
		xTempDate = DateSerial(Year(xTempDate)-1, Month(xTempDate), Day(xTempDate))
		call csGetGetudo(xTempDate,cint(xGetData(1,0)),cint(xGetData(3,0)),xLastYearGetudo)
	
		'年度(1年前)の取得
		xNendo = cfGetTaisyoNendo(xLastYearGetudo,cint(xGetData(0,0)),cint(xGetData(1,0)),_
		                          cint(xGetData(2,0)),cint(xGetData(3,0)))
		'期首日と期末日を求める
		call csChangeNendo(xNendo,cint(xGetData(0,0)),cint(xGetData(1,0)), _
		                   cint(xGetData(2,0)),cint(xGetData(3,0)),xKisyuSta,xKisyuEnd)
	
		'前年同月の月初～月末を求める
		call csGetGetudoDate(xLastYearGetudo,cint(xGetData(4,0)), cint(xGetData(3,0)), _
		                     xLastYearF,xLastYearT) 
	end if

    'データ取得
	agstrSql = "PF_経費予算入力取得 " & aglngKigyoCd & "," & agintTenpo & _
	           ",'" & agstrDate & "'," & agintKamokuKbn & _
	           "," & agintInputCondition & "," &  agintCopyCondition & _
	            ",'" & xLastYearF & "','" & xLastYearT & _
	            "','" & xKisyuSta & "','" & xKisyuEnd & "','" & xLastYearCopySta &_
	            "','" & xLastYearCopyEnd & "'"


	select case cfMkArraySearchData(agstrSql,agintCnt,xTempArr,True)	
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afSerchKeihi(): " & Err.Description & " : " & agstrsql, "Error", SESSION("PROCID"))
		afSetData = SQL_NG
		exit function
	case SQL_DATA_NONE	
		afSetData = SQL_DATA_NONE
		exit Function
	case SQL_SUCCESS	
		afSetData = SQL_SUCCESS
	end select
	
	'複写条件=前年同月時、取得データの整形を行う
	Dim xOldKmkCd
	Dim xKmkCnt
	Dim xRowCnt
	Dim xArrIdx
	Dim xCopyFData
	Dim xSvData
	Dim xNenCol
	
	'科目数をカウントする
	for aplngIdx = 0 to ubound(xTempArr,2)
		if aplngIdx = 0 then
			'1行目の科目コード設定
			xOldKmkCd = xTempArr(COLIDX_KAMOKU_CD,0)
		end if
			
		if cstr(xTempArr(COLIDX_KAMOKU_CD,aplngIdx)) <> cstr(xOldKmkCd) then
			xKmkCnt = xKmkCnt + 1
		end if
		xOldKmkCd = xTempArr(COLIDX_KAMOKU_CD,aplngIdx)
	next
	
	if agintInputCondition = 2 and agintCopyCondition = 2 then
		'取得データを配列に格納
		Redim Preserve agstrYosanDate(ubound(xTempArr,1)+12, xKmkCnt)
		'データの表示件数を設定(取得時、複数期間の場合は科目が重複して取得されるため)
		agintCnt = xKmkCnt + 1
		
		'科目コードが替わる場合、データをセット
		xOldKmkCd = ""
		xArrIdx = 0
		
		for aplngIdx = 0 to ubound(xTempArr,2)
			if cstr(xTempArr(COLIDX_KAMOKU_CD,aplngIdx)) <> cstr(xOldKmkCd) then
				if aplngIdx <> 0 then
					xArrIdx = xArrIdx + 1
				end if
				
				'配列をコピー
				for xRowCnt = 0 to ubound(xTempArr,1)
					agstrYosanDate(xRowCnt, xArrIdx) = xTempArr(xRowCnt, aplngIdx)
				next
				
				xOldKmkCd = xTempArr(COLIDX_KAMOKU_CD,aplngIdx)	
			end if
		next
		
		'配列に金額を追加
		'開始年月の算出
		xCopyFData = cdate(agstrCopyDateF & "/01")
		
		for aplngIdx = 0 to ubound(agstrYosanDate,2)
			'月の分だけ繰り返す
			for xRowCnt = 0 to agintDifDate
				xSvData = DateSerial(Year(xCopyFData)-1, Month(xCopyFData)+xRowCnt, 1)
				
				'年月の算出
				if Len(Month(xSvData)) = 1 then
					xNenCol = Year(xSvData) & "/0" & Month(xSvData)
				else
					xNenCol = Year(xSvData) & "/" & Month(xSvData)
				end if
				
				'科目コード、年月が一致する場合、実績金額をセットする
				for xArrIdx = 0 to ubound(xTempArr,2)
					if cstr(agstrYosanDate(COLIDX_KAMOKU_CD,aplngIdx)) = cstr(xTempArr(COLIDX_KAMOKU_CD,xArrIdx)) then
						if cstr(xTempArr(COLIDX_NENGETU, xArrIdx)) = xNenCol then
							agstrYosanDate(COLIDX_GETITEMCNT+xRowCnt, aplngIdx) = xTempArr(COLIDX_KINGAKU, xArrIdx)
						end if
					end if
				next
			next
		next
	else
		'取得データを配列に格納
		Redim Preserve agstrYosanDate(ubound(xTempArr,1), xKmkCnt)
		
		'配列をコピー
		for xRowCnt = 0 to ubound(xTempArr,1) 
			for aplngIdx = 0 to ubound(xTempArr,2) 
				agstrYosanDate(xRowCnt, aplngIdx) = xTempArr(xRowCnt, aplngIdx)
			next
		next
	end if
' -- add end Rev 11.5.6 by y.ikematsu
		
%>
    <script language="JavaScript">
    <!--
    var apstrSyuukeiCd = new Array();   //集計科目CD
<%
    aplngSyuukeiKamokuCnt = -1
    aplngSyuukeiKamokuCd_Sv = -1
    for aplngIdx = 0 to Ubound(agstrYosanDate,2)
        '集計科目がない
        if cint(agstrYosanDate(COLIDX_SYUUKEI_CD,aplngIdx)) = 0 then
%>        
            apstrSyuukeiCd[<%=aplngIdx%>] = -1;
<%
        '集計科目がある
        else
            '集計科目が変わっている
            if aplngSyuukeiKamokuCd_Sv <> cint(agstrYosanDate(COLIDX_SYUUKEI_CD,aplngIdx)) then
                '集計科目数カウントアップ
                aplngSyuukeiKamokuCnt = aplngSyuukeiKamokuCnt + 1
                aplngSyuukeiKamokuCd_Sv = cint(agstrYosanDate(COLIDX_SYUUKEI_CD,aplngIdx))
            end if
%>
            apstrSyuukeiCd[<%=aplngIdx%>] = <%=aplngSyuukeiKamokuCnt%>;   
<%
        end if  
    next
%>

	// 入力条件を格納
	var apintInputType = "";
    apintInputType = <%=agintInputCondition%>;

    -->
    </script>
<%    
end function
function afSerchKeihi
'************************************************************************
'*  関数名　　: afSerchKeihi
'*  版数　　　: 001
'*  機能概要　: 経費予算ファイル検索(検索時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	agstrsql =	"select F_経費予算F.科目CD " & _
				"from F_経費予算F inner join M_科目 on " & _
				"     F_経費予算F.企業CD = M_科目.企業CD " & _
                "and F_経費予算F.科目CD = M_科目.科目CD " & _
				"where F_経費予算F.企業CD = " & aglngKigyoCd & _
				"  AND F_経費予算F.店舗CD = " & agintTenpo & _
				"  AND F_経費予算F.年月 = '" & agstrDate & "'" & _
				"  AND M_科目.経費区分=" & agintKamokuKbn	         
	         	         
	select case cfMkArraySearchData(agstrSql,agintCdCnt,agintCdDate,True)	'検索データの取得
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afSerchKeihi(): " & Err.Description & " : " & agstrsql, "Error", SESSION("PROCID"))
		afSerchKeihi = SQL_NG
	case SQL_DATA_NONE
		afSerchKeihi = SQL_DATA_NONE
		
		agstrsql =	"select F_経費予算F.科目CD " & _
					"from F_経費予算F inner join M_科目 on " & _
					"     F_経費予算F.企業CD = M_科目.企業CD " & _
		            "and F_経費予算F.科目CD = M_科目.科目CD " & _
					"where F_経費予算F.企業CD = " & aglngKigyoCd & _
					"  AND F_経費予算F.店舗CD = " & agintTenpo & _
					"  AND F_経費予算F.年月 < '" & agstrDate & "'" & _
					"  AND M_科目.経費区分=" & agintKamokuKbn	         

		select case cfMkArraySearchData(agstrSql,agintCdCnt,agintCdDate,True)	'SQL用検索データの取得
		case SQL_NG
			Call csOutputLogTxt(Err.Number, "afSerchKeihi(): " & Err.Description & " : " & agstrsql, "Error", SESSION("PROCID"))
			afSerchKeihi = SQL_NG
		case SQL_DATA_NONE
			agintSerFlg = 0
		case SQL_SUCCESS
			agintSerFlg = 1
		end select
	case SQL_SUCCESS 	
		afSerchKeihi = SQL_SUCCESS
	end select
	
end function
sub asSetHTML
'************************************************************************
'*  関数名　　: asSetHTML
'*  版数　　　: 001
'*  機能概要　: 検索結果HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2002/04/03 Ver 002 集計科目の小計を表示する  by 田代
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
    Dim apintidx                    'ループ用カウンタ
    Dim apintSyuukeiKamokuCd_Sv     '集計科目CD
    
	Dim xStaDate					'複写先(FROM)
	Dim xEndDate					'複写先(TO)
	Dim xTempDate					
	Dim xColidx					    'ループカウンタ(列作成用)
	Dim xNenTitle                   '年度タイトル
	Dim xIdx
%>

	<body onload="CommandRedraw();afInitDisp();">
	<form name="frmMeisai" method="post" target="fraList" onsubmit="return false" action="meisai.asp?hidPhase=1">
		<table width="100%">
			<tr><td>
			<td width="100%" align="center">
				<table><tr><td width="30px" bgcolor="ffcc33" nowrap>&nbsp;</td><td>&nbsp;：未反映</td></tr></table>
			</td></tr>
		</table>

		<table ALIGN="center"  VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	  <% if agintInputCondition = "1" then %>
		<tr>
			<td width="50px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<label style="width:50px;height:15px;text-align:center"><font color="white">科目ｺｰﾄﾞ</font></label>
			</td>
			<td width="250px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<label style="width:250px;height:15px;text-align:center"><font color="white">科目名称</font></label>
			</td>
			
			<td width="100px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<label style="width:100px;height:15px;text-align:center"><font color="white">前年同月</font></label>
			</td>
			<td width="100px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<label style="width:100px;height:15px;text-align:center"><font color="white">過去12ヶ月</font></label>
			</td>	

			<td width="100px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<label style="width:100px;height:15px;text-align:center"><font color="white">予算金額</font></label>
			</td>
		</tr>
	  <% else %>
		<tr>
			<td width="50px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap rowspan="2">
				<label style="width:50px;height:15px;text-align:center"><font color="white">科目ｺｰﾄﾞ</font></label>
			</td>
			<td width="250px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap rowspan="2">
				<label style="width:250px;height:15px;text-align:center"><font color="white">科目名称</font></label>
			</td>
			
	        <% 
	        '複写先で指定範囲の列を作る
	        if agintInputCondition <> "1" then
				xTempDate = cdate(agstrCopyDateF & "/01")
			end if
	
	        for xColidx = 0 to agintDifDate
				if not xColidx = 0 then
					xTempDate = DateSerial(Year(xTempDate), Month(xTempDate)+1, 1)
				end if
				
				if Len(Month(xTempDate)) = 1 then
					xNenTitle = Year(xTempDate) & "/0" & Month(xTempDate)
				else
					xNenTitle = Year(xTempDate) & "/" & Month(xTempDate)
				end if
			%>
				<td width="100px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<label style="width:100px;height:15px;text-align:center"><font color="white"><%=xNenTitle%></font></label>
					<input type="hidden" name="hidNendo" value=<%=xNenTitle%>>
				</td>
			<%
	        next
			%>
		</tr>
		<tr>
		  <% for xColidx = 0 to agintDifDate %>
			<td width="100px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				  <label style="width:100px;height:15px;text-align:center"><font color="white">予算金額</font></label>
			</td>
		  <% next %>
		</tr>
	  <% end if %>

		<%
		apintSyuukeiKamokuCd_Sv = -1
		for apintidx = 0 to agintCnt-1
		    if cint(agstrYosanDate(COLIDX_SYUUKEI_CD,apintidx)) <> apintSyuukeiKamokuCd_Sv then 
		%>
		        <% if apintSyuukeiKamokuCd_Sv > 0 then %>
					<% if agintInputCondition = "1" then %>
						<tr>
						    <td nowrap height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
						        <%=agstrYosanDate(COLIDX_SYUUKEI_NM,apintidx-1)%>合計
						    </td>    
						    <td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
						    	<label style="width:100px;height:15px;text-align:right" id="lblSyuukei"></label>
						    </td>
						</tr>
						<input type="hidden" name="hidSyuukei" value="0">
					<% else %>
						<tr>
						    <td nowrap height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="2">
						        <%=agstrYosanDate(COLIDX_SYUUKEI_NM,apintidx-1)%>合計
						    </td> 
						    <% for xColidx = 0 to agintDifDate %>  
								<td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
									<label style="width:100px;height:15px;text-align:right" id="lblSyuukei"></label>
									<input type="hidden" name="hidSyuukei" value="0">
								</td>
							<% next %> 
						</tr>
					<% end if %>
		        <% end if %>
		        <% if cint(agstrYosanDate(COLIDX_SYUUKEI_CD,apintidx)) <> 0 then %>
		        <tr>
					<td width="50px" height="20px" align="right" bgcolor="<% = GF_TABLE_SUBFIELD %>" nowrap>
						<%=agstrYosanDate(COLIDX_SYUUKEI_CD,apintidx)%>
					</td>
					<% if agintInputCondition = "1" then %>
						<td width="250px" height="20px" align="left" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4" nowrap>
							<%=agstrYosanDate(COLIDX_SYUUKEI_NM,apintidx)%>
						</td>
					<% else %>
						<td width="250px" height="20px" align="left" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan=<%=2+agintDifDate%> nowrap>
							<%=agstrYosanDate(COLIDX_SYUUKEI_NM,apintidx)%>
						</td>
					<% end if %> 
				</tr>
		<%
		        end if
		    end if
		%>
				<tr>
					<td width="50px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
						<label style="width:50px;height:15px;text-align:right" id="lblKamokuCd<%=apintidx%>" ><%=agstrYosanDate(COLIDX_KAMOKU_CD,apintidx)%></label>
					</td>
					<td width="250px" height="20px" align="left" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
						<label style="width:250px;height:15px;text-align:left" id="lblKamoku<%=apintidx%>" ><%=agstrYosanDate(COLIDX_KAMOKU_NM,apintidx)%></label>
					</td>
					<% if agintInputCondition = "1" then
						'入力条件="入力"時 
						'予算金額テキストボックス背景色の設定
						Dim xBgColor
						xBgColor = ""
						if cint(agstrYosanDate(COLIDX_KEIHIEXISTFLG,apintIdx)) = 0 then
							xBgColor = "background-color:#ffcc33"
						else
							xBgColor = ""
						end if
					%>
						<td width="100px" height="15px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
							<label style="width:100px;height:15px;text-align:right" id="lblZennen<%=apintidx%>" >
							<%=FormatNumber(agstrYosanDate(COLIDX_ZENNENDOGETSU,apintIdx),0)%></label>
						</td>
						<td width="100px" height="15px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
							<label style="width:100px;height:15px;text-align:right" id="lblKako12Month<%=apintidx%>" >
							<%=FormatNumber(agstrYosanDate(COLIDX_KAKO12,apintIdx),0)%></label>
						</td>
						<td width="100px" height="15px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
							<input type=text style="width:100px;height:20px;text-align:right;<%=xBgColor%>" 
							onchange="afGoukei(<%=apintidx%>,false,0,false);afKingakuBGColorChange('<%=apintIdx%>',0,0);" maxlength=9  
							name="txtYosan<%=apintidx%>" value="<%=FormatNumber(agstrYosanDate(COLIDX_KINGAKU,apintIdx),0)%>">
						</td>
					  </tr>
				      <input type="hidden" name="hidKamokuCd<%=apintidx%>" value="<%=agstrYosanDate(COLIDX_KAMOKU_CD,apintidx)%>">
					  <input type="hidden" name="hidYosan<%=apintidx%>" value="0">
					  <input type="hidden" name="hidYosanDB<%=apintidx%>" value=<%=FormatNumber(agstrYosanDate(COLIDX_KINGAKU,apintIdx),0)%>>
					<% else
						'入力条件="複写"時 %>
						<% for xColidx = 0 to agintDifDate %>
							<td width="100px" height="15px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
								<% if agintCopyCondition = 1 then %>
									<input type=text style="width:100px;height:20px;text-align:right" 
										   onchange="afGoukei('<%=apintidx%>',false,<%=xColidx%>,false);
										             afKingakuBGColorChange('<%=apintidx%>',<%=agintDifDate%>,<%=xColidx%>);"
										   maxlength=9
										   name="txtYosan<%=apintidx%>" value=<%=FormatNumber(agstrYosanDate(COLIDX_KINGAKU,apintIdx),0)%>>
									<input type="hidden" name="hidYosanDB<%=apintidx%>" value=<%=FormatNumber(agstrYosanDate(COLIDX_KINGAKU,apintIdx),0)%>>
								<% else %>
									<input type=text style="width:100px;height:20px;text-align:right" 
										   onchange="afGoukei('<%=apintidx%>',false,<%=xColidx%>,false);
										             afKingakuBGColorChange('<%=apintidx%>',<%=agintDifDate%>,<%=xColidx%>);"
										   maxlength=9
										   name="txtYosan<%=apintidx%>" value=<%=FormatNumber(agstrYosanDate(COLIDX_GETITEMCNT+xColidx,apintIdx),0)%>>
									<input type="hidden" name="hidYosanDB<%=apintidx%>" value=<%=FormatNumber(agstrYosanDate(COLIDX_GETITEMCNT+xColidx,apintIdx),0)%>>
								<% end if %>	   
								<input type="hidden" name="hidYosan<%=apintidx%>" value="0">
							</td>
						<% next %>
						</tr>
						<input type="hidden" name="hidKamokuCd<%=apintidx%>" value="<%=agstrYosanDate(COLIDX_KAMOKU_CD,apintidx)%>">
					<% end if %>			
		<%		
		    apintSyuukeiKamokuCd_Sv = cint(agstrYosanDate(COLIDX_SYUUKEI_CD,apintidx))
		%>
		<!--データが1件の場合の判定用：集計科目CD保持 -->
		<input type="hidden" name="hidSyuukeiKamokuCd" value="<%=apintSyuukeiKamokuCd_Sv%>">
		<%
		next
		%>
		    <% if  apintSyuukeiKamokuCd_Sv > 0 then %>
			    <% if agintInputCondition = "1" then %>
					<tr>
					    <td nowrap height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
					        <%=agstrYosanDate(COLIDX_SYUUKEI_NM,agintCnt-1)%>合計
					    </td> 
					    <td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
					    	<label style="width:100px;height:15px;text-align:right" id="lblSyuukei"></label>
					    </td>
					</tr>
					<input type="hidden" name="hidSyuukei" value="0">
			    <% else %>
					<tr>
					    <td nowrap height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="2">
					        <%=agstrYosanDate(COLIDX_SYUUKEI_NM,agintCnt-1)%>合計
					    </td> 
					    <% for xColidx = 0 to agintDifDate %>  
							<td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
								<label style="width:100px;height:15px;text-align:right" id="lblSyuukei"></label>
								<input type="hidden" name="hidSyuukei" value="0">
							</td>
						<% next %> 
					</tr>
			    <% end if %>
		    <% end if %>
		<tr>
			<% if agintInputCondition = "1" then %>
				<td width="300px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" colspan="4" nowrap>
					<label style="width:300px;height:15px;text-align:center" id="lblMIdashi" ><font color="white">合計</font></label>
				</td>
				<td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
					<label style="width:100px;height:15px;text-align:right"  id="lblGoukei" ></label>
				</td>
			<% else %>
				<td width="300px" height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" colspan="2" nowrap>
					<label style="width:300px;height:15px;text-align:center" id="lblMIdashi" ><font color="white">合計</font></label>
				</td>
				<% for xColidx = 0 to agintDifDate %>  
					<td width="100px" height="20px" align="right" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
					<label style="width:100px;height:15px;text-align:right"  id="lblGoukei" ></label>
				</td>
				<% next %> 
			<% end if%>
		</tr>
	</table>
		<input type="hidden" name="hidDate" value="<%=agstrDate%>">
		<input type="hidden" name="hidTenpo" value="<%=agintTenpo%>">
		<input type="hidden" name="hidKigyo" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidintCnt" value="<%= agintCnt%>">
		<input type="hidden" name="hidAfter" value="<% = request("hidAfter") %>">
		<input type="hidden" name="hidBefore" value="<% = request("hidBefore") %>">
		<input type="hidden" name="hidSysDataY" value="<% = left(now,4) %>">
		<input type="hidden" name="hidSysDataM" value="<% = mid(now,6,2) %>">
		<input type="hidden" name="selectedTY" value="0">		<!--選択年-->
		<input type="hidden" name="selectedTM" value="0">		<!--選択月-->
		<input type="hidden" name="hidFlg" value="0">			<!--複写登録ﾌﾗｸﾞ-->
		<% if agintInputCondition = "1" then %>
			<input type="hidden" name="hidYosanG" value="0">
		<% else %>
			<% for xColidx = 0 to agintDifDate %>  
				<input type="hidden" name="hidYosanG" value="0">
			<% next %> 
		<% end if %>
		<input type="hidden" name="hidMonthY" value="<%=left(request("hidMonth"),4)%>">
		<input type="hidden" name="hidMonthM" value="<%=right(request("hidMonth"),2)%>">
		<input type="hidden" name="hidKamokuKbn" value="<%=agintKamokuKbn%>">
		<%
		for apintidx = 0 to agintCnt-1%>
		<input type="hidden" name="hidCopy<%=apintidx%>" value="0">
		<%next%>
		<input type="hidden" name="hidCopyG" value="0">
		<label id="lblSyuukei"></label>
		<input type="hidden" name="hidSyuukei">
	<input type="hidden" name="hidDifDate" value="<%=agintDifDate%>">
	<input type="hidden" name="hidInputCondition" value="<%=agintInputCondition%>">
	<input type="hidden" name="hidCopyF" value="<%=agstrCopyDateF%>">
	<input type="hidden" name="hidCopyT" value="<%=agstrCopyDateT%>">
	</form>
	</body>
	</html>

<%
end sub

sub asHTML(msgnum,msgYear,copYear)
'************************************************************************
'*  関数名　　: asHTML
'*  版数　　　: 001
'*  機能概要　: 処理後ＭＳＧＨＴＭＬ
'*  引数　　　: 新規・更新判断変数(gmGphase),登録年度
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/09 Ver 001 版数を001とする  by 宮城
'*            : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
'************************************************************************
    Dim apstrMsg

	select case msgnum
	case 0
		'入力条件=入力時の更新
		if agintInputCondition = 1 then
			apstrMsg = "" & left(msgYear,4) & "年" & cint(right(msgYear,2)) & "月分の更新が終了しました。"
		else
			'入力条件=複写時
			if agintDifDate <> 0 then
				apstrMsg = "" & left(copYear,4) & "年" & cint(right(copYear,2)) & "月から" & _
				           "" & left(request("hidCopyT"),4) & "年" & cint(right(request("hidCopyT"),2)) & "月分の更新が終了しました。"
			else
				apstrMsg = "" & left(copYear,4) & "年" & cint(right(copYear,2)) & "月分の更新が終了しました。"
			end if
		end if

	case 10
		apstrMsg = "" & left(copYear,4) & "年" & right(copYear,2) & "月分を" & left(msgYear,4) & "年" & cint(right(msgYear,2)) & "月分に複写しました。"
	case 2
		apstrMsg = "" & left(msgYear,4) & "年" & cint(right(msgYear,2)) & "月分の新規登録が終了しました。"	
	case 90
		apstrMsg = "更新時データベースエラー （管理者に連絡して下さい。）"
	case 92
		apstrMsg = "新規登録時データベースエラー （管理者に連絡して下さい。）"
	case 50,SQL_NG
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" 
	case SQL_DATA_NONE
		apstrMsg = "科目マスタに必要なデータが存在しません"
	end select
	%>
	<body onload="com.submit();">
	<form action="command.asp?hidCommandPhase=5" name="com" target="fraCommand" method="post">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="nendo" value="<%=msgYear%>">
	</form>
	</body>
	</html>
<%end sub%>