<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	

<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="class.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev.13.3.25 新規作成 by 田坂
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*            : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call asOutputLogTxt("asMain", "ajax.asp", "", "DB接続エラー")
		Response.End
	End If

    '処理振り分け
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_LAOD_MF
	    '明細部取得
		Call asLoadA_EigyouNippouNyuryokuMF()
    Case P_CON_PHASE_CTRL_COPY
	    '複写ボタン制御
		Call asControlFkushabutton()
	End Select

	'DB接続解除
	Call cfCloseDatabase

Sub asLoadA_EigyouNippouNyuryokuMF()
'************************************************************************
'*  関数名　　　: asLoadA_EigyouNippouNyuryokuMF
'*  機能概要　　: A_営業日報入力MFを取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xExistsFlag
Dim xPrevDate

    xExistsFlag = False

    'A_営業日報入力MFオブジェクト生成
	Redim Preserve apObjA_EigyouNippouNyuryokuMF_Fear(P_CON_MEISAI_ROWS-1)    'フェアー商品
	Redim Preserve apObjA_EigyouNippouNyuryokuMF(P_CON_MEISAI_ROWS-1)         '通常商品
	For xIdx = 0 To P_CON_MEISAI_ROWS - 1
        Set apObjA_EigyouNippouNyuryokuMF_Fear(xIdx) = New A_EigyouNippouNyuryokuMF 'フェアー商品
        Set apObjA_EigyouNippouNyuryokuMF(xIdx) = New A_EigyouNippouNyuryokuMF      '通常商品
	Next

    'フェアー商品
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MF.商品名 "
    xSql = xSql & "    , MF.税抜売価 "
    xSql = xSql & "    , MF.出数 "
    xSql = xSql & "    , MF.売上金額 "
    xSql = xSql & "    , MF.原価 "
    xSql = xSql & "FROM "
    xSql = xSql & "    dbo.A_営業日報入力MF MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MF.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND MF.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND MF.売上日 = '" & Request("Uriagebi") & "'"
    xSql = xSql & "    AND MF.商品区分 = 1 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    MF.商品区分 "
    xSql = xSql & "    , MF.行番号 "

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("asLoadA_EigyouNippouNyuryokuMF", "ajax.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Sub
		Case SQL_SUCCESS
            xExistsFlag = True
			For xIdx = 0 To P_CON_MEISAI_ROWS - 1
                If xIdx <= Ubound(xData,2) Then
                    With apObjA_EigyouNippouNyuryokuMF_Fear(xIdx)
                        .Shouhinmei		= xData(0,xIdx)    '商品名
                        .ZeinukiBaika	= xData(1,xIdx)    '税抜売価
                        '複写時は出数は出力しない
                        If Not Request("FukushaFlg") Then
                            .Shussu			= xData(2,xIdx)    '出数
                        End If
                        .UriageKingaku	= xData(3,xIdx)    '売上金額
                        .Genka			= xData(4,xIdx)    '原価
                    End With
                End If
			Next
	End Select

    '通常商品
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MF.商品名 "
    xSql = xSql & "    , MF.税抜売価 "
    xSql = xSql & "    , MF.出数 "
    xSql = xSql & "    , MF.売上金額 "
    xSql = xSql & "    , MF.原価 "
    xSql = xSql & "FROM "
    xSql = xSql & "    dbo.A_営業日報入力MF MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MF.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND MF.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND MF.売上日 = '" & Request("Uriagebi") & "'"
    xSql = xSql & "    AND MF.商品区分 = 2 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    MF.商品区分 "
    xSql = xSql & "    , MF.行番号 "

	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("asLoadA_EigyouNippouNyuryokuMF", "ajax.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Sub
		Case SQL_SUCCESS
            xExistsFlag = True
'			Redim Preserve apObjA_EigyouNippouNyuryokuMF(P_CON_MEISAI_ROWS-1)
			For xIdx = 0 To P_CON_MEISAI_ROWS - 1
                If xIdx <= Ubound(xData,2) Then
                    With apObjA_EigyouNippouNyuryokuMF(xIdx)
                        .Shouhinmei		= xData(0,xIdx)    '商品名
                        .ZeinukiBaika	= xData(1,xIdx)    '税抜売価
                        '複写時は出数は出力しない
                        If Not Request("FukushaFlg") Then
                            .Shussu			= xData(2,xIdx)    '出数
                        End If
                        .UriageKingaku	= xData(3,xIdx)    '売上金額
                        .Genka			= xData(4,xIdx)    '原価
                    End With
                End If
			Next
	End Select

    '複写かつデータがある場合は複写日の選択を残す
    If xExistsFlag And Request("FukushaFlg") Then
        xPrevDate = Request("Uriagebi")
    End If

    'データが無い場合かつ入力制御がかかっていないかつHFが存在しないかつ複写でない場合、直近のMFから取得する
    If (Not xExistsFlag) And (Not Request("InputControl")) And (Not Request("DataExistFlg")) And (Not Request("FukushaFlg")) Then
        'フェアー商品
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      MF.商品名 "
        xSql = xSql & "    , MF.税抜売価 "
        xSql = xSql & "    , MF.原価 "
        xSql = xSql & "    , MF.売上日 "
        xSql = xSql & "FROM "
        xSql = xSql & "    dbo.A_営業日報入力MF MF  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    MF.企業CD = " & Request("KigyouCode")
        xSql = xSql & "    AND MF.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "    AND MF.商品区分 = 1 "
        xSql = xSql & "    AND MF.売上日 = (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              MAX(PREV.売上日) AS 売上日  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            A_営業日報入力MF AS PREV  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            PREV.企業CD = " & Request("KigyouCode")
        xSql = xSql & "            AND PREV.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "            AND PREV.売上日 < '" & Request("Uriagebi") & "'"
        xSql = xSql & "    )  "
        xSql = xSql & "ORDER BY "
        xSql = xSql & "    MF.商品区分 "
        xSql = xSql & "    , MF.行番号 "

	    Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		    Case SQL_NG
		    'エラー
                Call asOutputLogTxt("asLoadA_EigyouNippouNyuryokuMF", "ajax.asp", xSql,"")
			    apintErrCd = P_CON_ERR_DATABASE_ERROR
			    Exit Sub
		    Case SQL_SUCCESS
                xPrevDate = xData(3,0)  '前回日付
			    For xIdx = 0 To P_CON_MEISAI_ROWS - 1
                    If xIdx <= Ubound(xData,2) Then
                        With apObjA_EigyouNippouNyuryokuMF_Fear(xIdx)
                            .Shouhinmei		= xData(0,xIdx)    '商品名
                            .ZeinukiBaika	= xData(1,xIdx)    '税抜売価
                            .Genka			= xData(2,xIdx)    '原価
                        End With
                    End If
			    Next
	    End Select

        '通常商品
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      MF.商品名 "
        xSql = xSql & "    , MF.税抜売価 "
        xSql = xSql & "    , MF.原価 "
        xSql = xSql & "    , MF.売上日 "
        xSql = xSql & "FROM "
        xSql = xSql & "    dbo.A_営業日報入力MF MF  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    MF.企業CD = " & Request("KigyouCode")
        xSql = xSql & "    AND MF.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "    AND MF.商品区分 = 2 "
        xSql = xSql & "    AND MF.売上日 = (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              MAX(PREV.売上日) AS 売上日  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            A_営業日報入力MF AS PREV  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            PREV.企業CD = " & Request("KigyouCode")
        xSql = xSql & "            AND PREV.店舗CD = " & Request("TenpoCode")
        xSql = xSql & "            AND PREV.売上日 < '" & Request("Uriagebi") & "'"
        xSql = xSql & "    )  "
        xSql = xSql & "ORDER BY "
        xSql = xSql & "    MF.商品区分 "
        xSql = xSql & "    , MF.行番号 "

	    Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		    Case SQL_NG
		    'エラー
                Call asOutputLogTxt("asLoadA_EigyouNippouNyuryokuMF", "ajax.asp", xSql,"")
			    apintErrCd = P_CON_ERR_DATABASE_ERROR
			    Exit Sub
		    Case SQL_SUCCESS
                xPrevDate = xData(3,0)  '前回日付
			    For xIdx = 0 To P_CON_MEISAI_ROWS - 1
                    If xIdx <= Ubound(xData,2) Then
                        With apObjA_EigyouNippouNyuryokuMF(xIdx)
                            .Shouhinmei		= xData(0,xIdx)    '商品名
                            .ZeinukiBaika	= xData(1,xIdx)    '税抜売価
                            .Genka			= xData(2,xIdx)    '原価
                        End With
                    End If
			    Next
	    End Select
    End If
%>

<!--フェアー商品-->
	    <table class="tbl_radius tbl_border" width="100%">
        	<colgroup>
		        <col width="25%">
		        <col width="15%">
		        <col width="10%">
		        <col width="20%">
		        <col width="10%">
		        <col width="10%">
		        <col width="10%">
	        </colgroup>
	        <tr>
		        <td nowrap class="cell_header cell_center">フェアー商品</td>
		        <td nowrap class="cell_header cell_center">売価(税抜)</td>
		        <td nowrap class="cell_header cell_center">出数</td>
		        <td nowrap class="cell_header cell_center">売上金額</td>
		        <td nowrap class="cell_header cell_center">原価</td>
		        <td nowrap class="cell_header cell_center">売上割合</td>
		        <td nowrap class="cell_header cell_center">原価率</td>
	        </tr>
            <%For xIdx = 0 To Ubound(apObjA_EigyouNippouNyuryokuMF_Fear) %>
	            <tr>
                    <!--フェアー商品-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtFearShouhinMei<%=xIdx%>" maxlength="50" class="txt_100per" value="<%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Shouhinmei %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>
		            </td>
                    <!--売価(税抜)-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtFearBaika<%=xIdx%>" id="idFearBaika_<%=xIdx%>" maxlength="7" class="txtNum7 CalcUriageKingaku CalcGenkaRitu CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).ZeinukiBaika %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		            </td>
                    <!--出数-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtFearShutuSu<%=xIdx%>" id="idFearShutuSu_<%=xIdx%>" class="txtNum7 CalcUriageKingaku CanmaFormat" maxlength="7" value="<%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Shussu %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>
		            </td>
                    <!--売上金額-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idFearUriageKingaku_<%=xIdx%>"><%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).UriageKingaku %></span>円
                        <input type="hidden" name="hidFearUriageKingaku<%=xIdx%>" id="idhidFearUriageKingaku_<%=xIdx%>" value="<%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).UriageKingaku %>">
		            </td>
                    <!--原価-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtFearGenka<%=xIdx%>" id="idFearGenka_<%=xIdx%>" class="txtNum10 CalcGenkaRitu CanmaFormat" maxlength="10" value="<%=apObjA_EigyouNippouNyuryokuMF_Fear(xIdx).Genka %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		            </td>
                    <!--売上割合-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idFearUriageWariai_<%=xIdx%>"></span>%
		            </td>
                    <!--原価率-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idFearGenkaRitu_<%=xIdx%>"></span>%
		            </td>
	            </tr>
            <%Next%>
        </table>
        <br />
<!--商品-->
	    <table class="tbl_radius tbl_border" width="100%">
        	<colgroup>
		        <col width="25%">
		        <col width="15%">
		        <col width="10%">
		        <col width="20%">
		        <col width="10%">
		        <col width="10%">
		        <col width="10%">
	        </colgroup>
	        <tr>
		        <td nowrap class="cell_header cell_center">商品</td>
		        <td nowrap class="cell_header cell_center">売価(税抜)</td>
		        <td nowrap class="cell_header cell_center">出数</td>
		        <td nowrap class="cell_header cell_center">売上金額</td>
		        <td nowrap class="cell_header cell_center">原価</td>
		        <td nowrap class="cell_header cell_center">売上割合</td>
		        <td nowrap class="cell_header cell_center">原価率</td>
	        </tr>
            <%For xIdx = 0 To Ubound(apObjA_EigyouNippouNyuryokuMF) %>
	            <tr>
                    <!--商品-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtShouhinMei<%=xIdx%>" maxlength="50" class="txt_100per" value="<%=apObjA_EigyouNippouNyuryokuMF(xIdx).Shouhinmei %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>
		            </td>
                    <!--売価(税抜)-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtBaika<%=xIdx%>" id="idBaika_<%=xIdx%>" maxlength="7" class="txtNum7 CalcUriageKingaku CalcGenkaRitu CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuMF(xIdx).ZeinukiBaika %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		            </td>
                    <!--出数-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtShutuSu<%=xIdx%>" id="idShutuSu_<%=xIdx%>" maxlength="7" class="txtNum7 CalcUriageKingaku CanmaFormat" value="<%=apObjA_EigyouNippouNyuryokuMF(xIdx).Shussu %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>
		            </td>
                    <!--売上金額-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idUriageKingaku_<%=xIdx%>"><%=apObjA_EigyouNippouNyuryokuMF(xIdx).UriageKingaku %></span>円
                        <input type="hidden" name="hidUriageKingaku<%=xIdx%>" id="idhidUriageKingaku_<%=xIdx%>" value="<%=apObjA_EigyouNippouNyuryokuMF(xIdx).UriageKingaku %>">
		            </td>
                    <!--原価-->
		            <td nowrap class="cell_field cell_center">
			            <input type="text" name="txtGenka<%=xIdx%>" id="idGenka_<%=xIdx%>" class="txtNum10 CalcGenkaRitu CanmaFormat" maxlength="10" value="<%=apObjA_EigyouNippouNyuryokuMF(xIdx).Genka %>"
			             onkeydown="if(event.keyCode==13){afEnterToTab(this)};"/>&nbsp;&nbsp;円
		            </td>
                    <!--売上割合-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idUriageWariai_<%=xIdx%>"></span>%
		            </td>
                    <!--原価率-->
		            <td nowrap class="cell_field cell_right">
			            <span id="idGenkaRitu_<%=xIdx%>"></span>%
		            </td>
	            </tr>
            <%Next%>
        </table>

<%Call csRoundNumber() '数値を丸める%>
<script type="text/javascript">
<!--
    $(function () {

        //複写日をセット
        $('#idselFukushabi_Year').val('<%=Left(xPrevDate,4) %>');
        $('#idselFukushabi_Month').val('<%=Mid(xPrevDate,6,2) %>');
        $('#idselFukushabi_Day').val('<%=Right(xPrevDate,2) %>');

        <%If Request("InputControl") Then %>
            //TextBoxを入力不可に
            asjDisableText();
        <%End If%>

        //複写かつデータが無い場合
        <%If Request("FukushaFlg") And (Not xExistsFlag) Then %>
            alert('指定した日のデータはありません');
        <%End If%>

		//------------------------------------------------
        // 売上金額の計算
		//------------------------------------------------
        //画面ロード時
		$(".CalcUriageKingaku").each(function(){
            var jIdx //オブジェクトのインデックス
            jIdx = csjGetIdx($(this));

            //売上金額の計算
            asjCalcUriageKingaku(jIdx,csjIsFear($(this)));

            //売上割合の計算
            asjCalcUriageWariai(jIdx,csjIsFear($(this)));
		});

        //売価or出数変更時
		$('.CalcUriageKingaku').change(function () {
            var jIdx //オブジェクトのインデックス
            jIdx = csjGetIdx($(this));

            //売上金額の計算
            asjCalcUriageKingaku(jIdx,csjIsFear($(this)));

            //売上割合の計算
            asjCalcUriageWariai(jIdx,csjIsFear($(this)));
		});

		//------------------------------------------------
        // 原価率の計算
		//------------------------------------------------
        //売価or原価変更時
		$(".CalcGenkaRitu").each(function(){
            var jIdx //オブジェクトのインデックス
            jIdx = csjGetIdx($(this));
            
            //原価率の計算
            asjCalcGenkaRitu(jIdx,csjIsFear($(this)));
		});
        //売価or原価変更時
		$('.CalcGenkaRitu').change(function () {
            var jIdx //オブジェクトのインデックス
            jIdx = csjGetIdx($(this));
            
            //原価率の計算
            asjCalcGenkaRitu(jIdx,csjIsFear($(this)));
		});

		//------------------------------------------------
        // カンマ編集
		//------------------------------------------------
		$(".CanmaFormat").each(function(){
            afCanmaFormat(this);
		});
		$('.CanmaFormat').change(function () {
            afCanmaFormat(this);
		});
		$(".CanmaFormat_span").each(function(){
            afCanmaFormat_span(this);
		});
    })

//オブジェクトのインデックスを取得
function csjGetIdx(jObj) {
    var jId            //オブジェクトのID
    var jIdx_Uuder_Bar //アンダーバーの位置
    var jIdx           //オブジェクトのインデックス

    jId = jObj.attr("id");
    jIdx_Uuder_Bar = jId.search('_');
    jIdx = jId.slice(jIdx_Uuder_Bar + 1);
    return jIdx;
}

//フェアー商品のIDかどうか判別
function csjIsFear(jObj) {
    var jId            //オブジェクトのID

    jId = jObj.attr("id");
    if (jId.search('Fear') == -1) {
        return false;
    } else {
        return true;
    }
}

//売上金額を計算
function asjCalcUriageKingaku(jIdx,jFearFlg) {
    var jUriageKingaku
    var jFear

    if (jFearFlg) {
        jFear = 'Fear';
    } else {
        jFear = '';
    }

    //売価または出数が入っていない場合、処理を抜ける
    if ($('#id' + jFear + 'Baika_'+jIdx).val()=='' || $('#id' + jFear + 'ShutuSu_'+jIdx).val()=='') {
        //空をセット
        $('#id' + jFear + 'UriageKingaku_' + jIdx).text(cfChgNumToStr(''));
        $('#idhid' + jFear + 'UriageKingaku_' + jIdx).val('');
        return;
    }

    //全角→半角
	$('#id' + jFear + 'Baika_'+jIdx).each(function(){
        csFuncToHankaku(this);
	});
	$('#id' + jFear + 'ShutuSu_'+jIdx).each(function(){
        csFuncToHankaku(this);
	});

    //カンマ削除
    $('#id' + jFear + 'Baika_'+jIdx).val($('#id' + jFear + 'Baika_'+jIdx).val().replace(/,/g,''));
    $('#id' + jFear + 'ShutuSu_'+jIdx).val($('#id' + jFear + 'ShutuSu_'+jIdx).val().replace(/,/g,''));
//    $('#id' + jFear + 'Baika_'+jIdx).val(cfChgStrToNum($('#id' + jFear + 'Baika_'+jIdx).val()));
//    $('#id' + jFear + 'ShutuSu_'+jIdx).val(cfChgStrToNum($('#id' + jFear + 'ShutuSu_'+jIdx).val()));

    //売上金額 = 売価 * 出数
    jUriageKingaku = $('#id' + jFear + 'Baika_'+jIdx).val() * $('#id' + jFear + 'ShutuSu_'+jIdx).val();

    //数値でない場合、空白
    if (isNaN(jUriageKingaku)) {
        jUriageKingaku = '';
    }else {
        //小数点以下を切捨て
        jUriageKingaku = Math.floor(jUriageKingaku);
    }
    
    //計算値をセット
    $('#id' + jFear + 'UriageKingaku_' + jIdx).text(cfChgNumToStr(jUriageKingaku));
    $('#idhid' + jFear + 'UriageKingaku_' + jIdx).val(jUriageKingaku);

    //カンマ編集
    $('#id' + jFear + 'Baika_'+jIdx).val(cfChgNumToStr($('#id' + jFear + 'Baika_'+jIdx).val()));
    $('#id' + jFear + 'ShutuSu_'+jIdx).val(cfChgNumToStr($('#id' + jFear + 'ShutuSu_'+jIdx).val()));
}

//売上割合を計算
function asjCalcUriageWariai(jIdx,jFearFlg) {
    var jUriageWariai
    var jFear

    if (jFearFlg) {
        jFear = 'Fear';
    } else {
        jFear = '';
    }

    //売価または出数または売上金額(ヘッダ)が入っていない場合、処理を抜ける
    if ($('#id' + jFear + 'Baika_'+jIdx).val()=='' || $('#id' + jFear + 'ShutuSu_'+jIdx).val()=='' || $('#idUriageKingaku').text() == '') {
        //空をセット
        $('#id' + jFear + 'UriageWariai_' + jIdx).text('');
        return;
    }

    //カンマ削除
    $('#id' + jFear + 'UriageKingaku_'+jIdx).text($('#id' + jFear + 'UriageKingaku_'+jIdx).text().replace(/,/g,''));
    $('#idUriageKingaku').text($('#idUriageKingaku').text().replace(/,/g,''));
//    $('#id' + jFear + 'UriageKingaku_'+jIdx).text(cfChgStrToNum($('#id' + jFear + 'UriageKingaku_'+jIdx).text()));
//    $('#idUriageKingaku').text(cfChgStrToNum($('#idUriageKingaku').text()));

    //売上割合 = 売上金額(明細) / 売上金額(ヘッダ) * 100
    jUriageWariai = $('#idhid' + jFear + 'UriageKingaku_' + jIdx).val() / $('#idUriageKingaku').text() * 100;

    //数値でない場合、空白
    if (isNaN(jUriageWariai)) {
        jUriageWariai = '';
    }else {
        //小数点第2位を四捨五入
        jUriageWariai = Math.round(jUriageWariai*10)/10;
    }

    //計算値をセット
    $('#id' + jFear + 'UriageWariai_' + jIdx).text(cfChgNumToStr(jUriageWariai));

    //カンマ編集
    $('#id' + jFear + 'UriageKingaku_'+jIdx).text(cfChgNumToStr($('#id' + jFear + 'UriageKingaku_'+jIdx).text()));
    $('#idUriageKingaku').text(cfChgNumToStr($('#idUriageKingaku').text()));
}

//原価率を計算
function asjCalcGenkaRitu(jIdx,jFearFlg) {
    var jGenkaRitu
    var jFear

    if (jFearFlg) {
        jFear = 'Fear';
    } else {
        jFear = '';
    }

    //全角→半角
	$('#id' + jFear + 'Baika_'+jIdx).each(function(){
        csFuncToHankaku(this);
	});
	$('#id' + jFear + 'Genka_'+jIdx).each(function(){
        csFuncToHankaku(this);
	});

    //売価または原価が入っていない場合、処理を抜ける
    if ($('#id' + jFear + 'Baika_'+jIdx).val()=='' || $('#id' + jFear + 'Genka_'+jIdx).val()=='') {
        //空をセット
        $('#id' + jFear + 'GenkaRitu_' + jIdx).text(cfChgNumToStr(''));
        return;
    }

    //カンマ削除
    $('#id' + jFear + 'Baika_'+jIdx).val($('#id' + jFear + 'Baika_'+jIdx).val().replace(/,/g,''));
    $('#id' + jFear + 'Genka_'+jIdx).val($('#id' + jFear + 'Genka_'+jIdx).val().replace(/,/g,''));
//    $('#id' + jFear + 'Baika_'+jIdx).val(cfChgStrToNum($('#id' + jFear + 'Baika_'+jIdx).val()));
//    $('#id' + jFear + 'Genka_'+jIdx).val(cfChgStrToNum($('#id' + jFear + 'Genka_'+jIdx).val()));

    //原価率 = 原価 / 売価 * 100
    jGenkaRitu = $('#id' + jFear + 'Genka_' + jIdx).val() / $('#id' + jFear + 'Baika_' + jIdx).val() * 100;

    //数値でない場合、空白
    if (isNaN(jGenkaRitu) || jGenkaRitu == Infinity) {
        jGenkaRitu = '';
    }else {
        //小数点第2位を四捨五入
        jGenkaRitu = Math.round(jGenkaRitu*10)/10;
    }

    //計算値をセット
    $('#id' + jFear + 'GenkaRitu_' + jIdx).text(cfChgNumToStr(jGenkaRitu));

    //カンマ編集
    $('#id' + jFear + 'Baika_'+jIdx).val(cfChgNumToStr($('#id' + jFear + 'Baika_'+jIdx).val()));
    $('#id' + jFear + 'Genka_'+jIdx).val(cfChgNumToStr($('#id' + jFear + 'Genka_'+jIdx).val()));
}

//-->
</script>
<%
End Sub

Sub asControlFkushabutton()
'************************************************************************
'*  関数名　　　: asControlFkushabutton
'*  機能概要　　: 複写ボタンを制御
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
%>
<script type="text/javascript">
<!--
    <%If afIsExistsMF() Then%>
        $('#imgCopy').attr('src','<%=G_CON_IMG_BTN_COPY_SHORT%>');
        $('#imgCopy').addClass('point');
        $('#imgCopy').attr('disabled','');
    <%Else%>
        $('#imgCopy').attr('src','<%=G_CON_IMG_BTN_COPY_SHORT_OFF%>');
        $('#imgCopy').removeClass('point');
        $('#imgCopy').attr('disabled','disabled');
    <%End If%>
//-->
</script>
<%
End Sub

Function afIsExistsMF()
'************************************************************************
'*  関数名　　　: afIsExistsMF
'*  機能概要　　: MF存在確認
'*  引数　　　　: 無し
'*  戻り値　　　: True:MFあり / False:MFなし
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql
Dim xData
Dim xExistsFlag

    afIsExistsMF = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_営業日報入力MF MF  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MF.企業CD = " & Request("KigyouCode")
    xSql = xSql & "    AND MF.店舗CD = " & Request("TenpoCode")
    xSql = xSql & "    AND MF.売上日 = '" & Request("Uriagebi") & "'"

	Select Case cfGetSearchData(xSql, xData, False)
		Case SQL_NG
		'エラー
            Call asOutputLogTxt("afIsExistsMF", "ajax.asp", xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_SUCCESS
            afIsExistsMF = True
		Case SQL_DATA_NONE
            afIsExistsMF = False
	End Select

End Function
%>