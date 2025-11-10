import oracledb
import datetime
import xlwings
import os
import tkinter
import tkinter.filedialog
import tkinter.messagebox
from sys import exit
import tkinter as tk
from tkinter import simpledialog
import sys
import traceback
import configparser

# フィールド変数
# メッセージタイトル用文字列
Prgname = '部品構成一覧(国際)取得プログラム'

# DB接続Client Instant Client 11.2 のパスを指定する
INSTANT_CLIENT_DIR = r"C:\app\product\11.2.0\client_1\bin"

# 階層表示のカウント用変数
levCnt = 0

# 値取得ダイアログ表示用メソッド
def get_user_input(prompt_text, dialog_title, default_val):
    root = tk.Tk()
    root.withdraw() # メインウィンドウを非表示にする

    # 入力ダイアログを表示
    user_input = simpledialog.askstring(title=dialog_title,
                                        prompt=prompt_text,
                                        initialvalue=default_val)

    # rootウィンドウを破棄して終了
    root.destroy()
    
    return user_input

# 製造ASSYMSTからASSYIDを取得するメソッド
def get_mfct_assyid(bAssyflg,strKey):

    if bAssyflg:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM DILN.製造ASSYMST WHERE SI部品番号2 = '" + str(strKey) + "' GROUP BY ASSYID "
    else:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM DILN.製造ASSYMST WHERE ユーザASSYCD = '" + str(strKey) + "' GROUP BY ASSYID "

    cursor.execute(strsql)
    Assydata = cursor.fetchone()

    if Assydata is not None:
        return Assydata[0],Assydata[1]
    else:
        return 0,0

# ASSYMSTからASSYIDを取得するメソッド
def get_tec_assyid(bAssyflg,strKey):
    
    if bAssyflg:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM DILN.ASSYMST WHERE SI部品番号2 = '" + str(strKey) + "' GROUP BY ASSYID "
    else:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM DILN.ASSYMST WHERE ユーザASSYCD = '" + str(strKey) + "' GROUP BY ASSYID "

    cursor.execute(strsql)
    Assydata = cursor.fetchone()

    if Assydata is not None:
        return Assydata[0],Assydata[1]
    else:
        return 0,0

# 技術ASSY構成MSTからASSY製品のリストを取得するメソッド
def get_tec_assy_list(assyid,revision):

    strsql =("SELECT B.SI部品番号2 " +
             "FROM DILN.技術ASSY構成MST A " +
             "left join (select distinct ASSYID,SI部品番号2 from DILN.ASSYMST) B on A.部品ID = B.ASSYID " +
             "WHERE A.ASSYID = '" + str(assyid) + "' And A.SI整理変更番号 = " + str(revision) + " " +
             "And A.削除F Is Null AND A.代替NO = 1 AND A.部品区分 = 'A'"
            )
    
    cursor.execute(strsql)
    AssyList = cursor.fetchall()

    return AssyList

# 製造ASSY構成MSTから1階層分の部品一覧を取得するメソッド
def get_part_list(assyid,revision):
    
    # グローバル変数を参照したいので宣言
    global levCnt
    global ExCnt
    global CalPrice

    # 階層をインクリメント
    levCnt += 1

    # No追加用の変数を宣言
    Cnt = 1

    # 格納しなおし用の配列を宣言
    rePartList = list()

    # SI部品番号の末尾が「S」か「T」の場合はGENERALから取得する
    strsql = "select SI部品番号 from 製造ASSYMST A where A.ASSYID = " + str(assyid) + " and A.SI変更番号 = " + str(revision)
    cursor.execute(strsql)
    siPartNo = cursor.fetchone()[0]

    # データを取得
    if str(siPartNo)[-1] == 'S' or str(siPartNo)[-1] == 'T':
        strsql = ("SELECT A.表NO,A.代替NO,case A.部品区分 when 'A' then E.ユーザASSYCD2 else B.優先部品CD2 end as 部品コード, " +
                "A.SI変更番号, case A.部品区分 when 'A' then E.部品表名 else B.固有部品名 end as 固有部品名, " +
                "A.員数,B.種類名,case A.部品区分 when 'A' then '' else B.部品メーカ end as メーカー, " +
                "' ',A.部品ID,' ',A.手配業者CD,case A.部品区分 when 'A' then '' else D.業者名 end as 手配業者名 " +
                "FROM GENERAL.製造ASSY構成MST A  " +
                "left join GENERAL.部品名MST B on A.部品ID = B.部品ID " +
                "left join GENERAL.部品情報1MST C on A.部品ID = C.部品ID " +
                "left join GENERAL.業者MST D on C.基本購入先CD = D.業者CD " +
                "left join GENERAL.製造ASSYMST E on A.部品ID = E.ASSYID and A.SI変更番号 = E.SI整理変更番号 " +
                "WHERE A.ASSYID = " + str(assyid) + " And A.SI整理変更番号 = " + str(revision) +
                " And A.削除F Is Null AND A.代替NO = 1 order by A.部品区分 desc "
                )
    else:
        strsql = ("SELECT A.表NO,A.代替NO,case A.部品区分 when 'A' then E.ユーザASSYCD2 else B.優先部品CD2 end as 部品コード, " +
                "A.SI変更番号, case A.部品区分 when 'A' then E.部品表名 else B.固有部品名 end as 固有部品名, " +
                "A.員数,B.種類名,case A.部品区分 when 'A' then '' else B.部品メーカ end as メーカー, " +
                "F.通貨種別,A.部品ID,' ',A.手配業者CD,case A.部品区分 when 'A' then '' else D.業者名 end as 手配業者名 " +
                "FROM DILN.製造ASSY構成MST A  " +
                "left join DILN.部品名MST B on A.部品ID = B.部品ID " +
                "left join DILN.部品情報1MST C on A.部品ID = C.部品ID " +
                "left join DILN.業者MST D on C.基本購入先CD = D.業者CD " +
                "left join DILN.製造ASSYMST E on A.部品ID = E.ASSYID and A.SI変更番号 = E.SI整理変更番号 " +
                "left join DILN.通貨FIL F on A.部品ID = F.部品ID " +
                "WHERE A.ASSYID = " + str(assyid) + " And A.SI整理変更番号 = " + str(revision) +
                " And A.削除F Is Null AND A.代替NO = 1 order by A.部品区分 desc "
                )
    
    cursor.execute(strsql)
    PartList = cursor.fetchall()

    for partdata in PartList:
        partdata = list(partdata)
        # 部品単価を取得
        if str(siPartNo)[-1] == 'S' or str(siPartNo)[-1] == 'T':
            partdata[9] = get_Part_Cst(partdata[9],G_PartCst)
            CalPrice.append('=L'+str(ExCnt)+'*'+noRefRate)
        else:
            partdata[9] = get_Part_Cst(partdata[9],D_PartCst)
            if partdata[8] == '元':
                CalPrice.append('=L'+str(ExCnt)+'/100*'+GenRate+'*'+noRefRate)
            else:
                CalPrice.append('')
        partdata.insert(0,levCnt) # 階層を追加
        partdata.insert(0,Cnt) # Noを追加
        Cnt += 1
        ExCnt += 1
        rePartList.append(partdata)

    return rePartList

# 製造ASSY構成MSTから部品の一覧を取得
def Parts_list_M(strAssycd,bflg):
    
    strAssyid,siCNo = get_mfct_assyid(bflg,strAssycd)

    if strAssyid is not None and strAssyid != 0:
        AllPart_list.extend(get_part_list(strAssyid,siCNo))

# 技術ASSY構成MSTからASSY部品を取得して部品一覧取得メソッドを実行
def Parts_list_G(strAssycd,bflg):
    
    strAssyid,siCNo = get_tec_assyid(bflg,strAssycd)

    if strAssyid is not None and strAssyid != 0:

        SiNo_List = get_tec_assy_list(strAssyid,siCNo)

        for SiNo in SiNo_List:
            Parts_list_M(SiNo[0],True)
            Parts_list_G(SiNo[0],True)


# 部品単価取得メソッド
def get_Part_Cst(part_id,PartCst):

    # 単価取得用に当日日付を取得
    today = datetime.datetime.today()

    # 単価の値
    cstValue = ""
    for PC_row in PartCst:
        # 部品IDが一致したら処理を実施
        if PC_row[0] == part_id:
            for i in range(4,17):
                # 偶数列(予定日付)の時に確認
                if i%2==0:
                    # 予定日付が未来日になったら前の単価を取得
                    if PC_row[i] is not None:
                        if today > PC_row[i]:
                            cstValue = PC_row[i+1]
                        elif today < PC_row[i]:
                            break
            break

    return cstValue



# ASSYコードの入力用ダイアログを表示
prompt = "データを取得したい製品のASSYコードを入力してください"
title = "ASSYコードの入力"
input_AssyCd = get_user_input(prompt, title,'')

if input_AssyCd is None:
    tkinter.messagebox.showinfo(Prgname,'ASSYコードが入力されていません。\n処理を終了します。')
    exit()

# 空白とハイフンを削除
get_AssyCd = str(input_AssyCd).replace(" ", "").replace("　", "").replace("-", "").replace("ー", "")

# ファイル名用に年月日時間を文字列で取得
strnow = datetime.datetime.now().strftime("%Y%m%d")

# 設定ファイル選択ダイアログの表示設定
fTyp_conf = [("","ini")]
iDir = os.path.abspath(os.getcwd())

# 設定ファイルのパスの取得
tkinter.messagebox.showinfo(Prgname,'単価計算設定ファイルを選択してください')
ini_path = tkinter.filedialog.askopenfilename(filetypes = fTyp_conf,initialdir = iDir)

# 必要な値が指定されていなかったら処理終了
if len(ini_path) == 0:
    tkinter.messagebox.showinfo(Prgname,'設定ファイルが指定されていません。\n処理を終了します。')
    exit()

# 設定ファイル読み込み
config = configparser.ConfigParser()
config.read(ini_path, encoding='utf-8')

# 設定値を取得
GenRate = config['PROC']['GenRate']
noRefRate = config['PROC']['noRefRate']

msg = ('以下の設定で単価計算を実行します。\nよろしいですか？' +
       '\n\n元のレート：' + GenRate +
       '\n増値税率：' + noRefRate
)
result = tkinter.messagebox.askyesno(Prgname,msg)

if result == False:
    exit()

# 未入力の場合は0を代入
if len(GenRate) == 0:
    GenRate = '0'
if len(GenRate) == 0:
    noRefRate = '0'

# ファイル選択ダイアログの表示設定
root = tkinter.Tk()
root.withdraw()
fTyp = [("","xls"),("","xlsx")]
ifile = "製造ASSY構成(大連) "+ input_AssyCd + "_" + strnow +".xlsx"

# Excelファイル出力先のパスの取得
tkinter.messagebox.showinfo(Prgname,'出力するExcelファイルの場所を指定してください')
put_path = tkinter.filedialog.asksaveasfilename(filetypes = fTyp,initialdir = iDir,initialfile=ifile)

# 必要な値が指定されていなかったら処理終了
if len(put_path) == 0:
    tkinter.messagebox.showinfo(Prgname,'ファイル出力先が指定されていません。\n処理を終了します。')
    exit()

# Thickモードを有効化
try:
    oracledb.init_oracle_client(lib_dir=INSTANT_CLIENT_DIR)
except oracledb.Error as e:
    tkinter.messagebox.showerror(Prgname,f"Thickモードの有効化に失敗しました: {e}")
    exit()

# 接続情報の設定
dsn = oracledb.makedsn('XXXXXX','1521','XXXXXX')

# 接続
try:
    # excelアプリの非表示を設定
    app = xlwings.App(visible=False,add_book=False)
    
    # DBに接続
    connection = oracledb.connect(
        user="XXXXX",
        password="XXXXX",
        dsn=dsn
    )

    # カーソルを作成
    cursor = connection.cursor()

    # DILNの部品単価の一覧を取得しておく
    sql = "SELECT * FROM DILN.部品単価FIL"
    cursor.execute(sql)
    D_PartCst = cursor.fetchall()

    # GENERALの部品単価の一覧を取得しておく
    sql = "SELECT * FROM GENERAL.部品単価FIL"
    cursor.execute(sql)
    G_PartCst = cursor.fetchall()

    # 部品構成一覧格納用の変数を宣言しておく
    AllPart_list = list()

    # 計算された単価格の用の変数
    CalPrice = list()

    # 行数カウント用の変数
    ExCnt = 2

    # 構成部品一覧を取得
    Parts_list_M(get_AssyCd,False)
    Parts_list_G(get_AssyCd,False)

    if len(AllPart_list) > 0:

        # Excelファイルを作成
        wb = app.books.add()
        sh = wb.sheets[0]

        # ヘッダーを設定
        sh.range('A1').value = ['No','階層','表NO','代替NO','部品コード','変更番号','固有部品名','員数','部品種類','メーカー','通貨','単価','単価(計算)','手配業者コード','手配業者名']

        # マスタデータを設定
        sh.range('A2').value = AllPart_list

        # 計算済み単価を設定
        CalPrice_column = [[f] for f in CalPrice] #縦に適用するためにリストのリスト型に変換
        sh.range('M2:M'+str(ExCnt-1)).formula = CalPrice_column

        # 単価の列の書式を数字に変更
        #sh.range("H2:H"+str(len(PartMst)+1)).api.NumberFormat = "0.00"

        # 単価を設定
        #sh.range('H2').options(transpose=True).value = cstlist

        # 列の幅を値に合わせて調整
        sh.autofit(axis='columns')
        sh.range('A:M').autofit()

        # Excelを保存
        wb.save(put_path)

    else:
        tkinter.messagebox.showinfo(Prgname,'指定されたASSYコードでデータが取得できませんでした。\n入力ミスがないか確認してください。\n処理を終了します。')            
    
except oracledb.Error as e:
    error_obj, = e.args
    tkinter.messagebox.showerror(Prgname,f"データベース接続エラー: {error_obj.message}")
except Exception as ex:
    tkinter.messagebox.showerror('致命的なエラー', f"処理中にエラーが発生しました: {ex}")

    # 現在の例外情報を含むTracebackオブジェクトを取得
    exc_type, exc_obj, exc_tb = sys.exc_info() 
    
    # tracebackオブジェクトから、スタックトレースの最後のフレーム（エラーが発生した場所）を取得
    # tb_lineno は、そのフレームでの行番号を示します。
    last_frame = traceback.extract_tb(exc_tb)[-1]
    
    file_name = last_frame.filename
    line_number = last_frame.lineno
    function_name = last_frame.name
    
    print("--- エラー詳細 ---")
    print(f"エラー内容: {ex}")
    print(f"ファイル名: {file_name}")
    print(f"関数名: {function_name}")
    print(f"エラー行数: {line_number}")
finally:
    # DB接続を切断
    if 'connection' in locals():connection.close()
    # Excelのプロセスを終了
    if 'wb' in locals(): wb.close()
    if app: app.quit()