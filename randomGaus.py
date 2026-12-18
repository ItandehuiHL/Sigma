import random
import numpy as np
from scipy import stats
import win32com.client
import pythoncom
import os
import base64

def convert_image(image_path):
    with open(image_path, "rb") as image_file:
        encoded_string = base64.b64encode(image_file.read()).decode("utf-8")
    return encoded_string

def random_gaussian(upl, lwl, len):
    p_n = 0.0
    u_lmt = upl
    l_lmt = lwl
    mean = (u_lmt + l_lmt) / 2

    number = random.uniform(2.5, 7.5)
    dev_std = (u_lmt - mean) / (3 * number)

    while p_n < 0.05:
        gauss = []

        for i in range(len):
            gauss.append(random.gauss(mean, dev_std))
        
        stat_n, p_n = stats.shapiro(gauss)
    return gauss

def cpk_estudio(upl, lwl, name):
    pythoncom.CoInitialize()
    try:
        return _cpk_estudio(upl, lwl, name)
    finally:
        pythoncom.CoUninitialize()

def _cpk_estudio(upl, lwl, name):
    u_lmt = upl
    l_lmt = lwl
    mean = (u_lmt + l_lmt) / 2

    mtb = win32com.client.Dispatch("Mtb.Application.1")
    mtb.UserInterface.Visible = False
    mtb.UserInterface.DisplayAlerts = False

    columns = mtb.ActiveProject.ActiveWorksheet.Columns
    column = columns.Add()
    column.Name = "CPK"
    column.SetData(random_gaussian(u_lmt, l_lmt, 125))

    columns.Add().Name = "Mean1" 
    columns.Add().Name = "StDev1"
    columns.Add().Name = "PPL"
    columns.Add().Name = "PPU"
    columns.Add().Name = "Subgroup"
    columns.Add().Name = "Mean2"
    columns.Add().Name = "Numerator"
    columns.Add().Name = "Denominator"
    columns.Add().Name = "Sp"
    columns.Add().Name = "Constant4"
    columns.Add().Name = "SdWithin"
    columns.Add().Name = "Mean3"
    columns.Add().Name = "CPL"
    columns.Add().Name = "CPU"
    columns.Add().Name = "Range1"
    columns.Add().Name = "ByVar4"
    columns.Add().Name = "Mean4"
    columns.Add().Name = "Mean5"
    columns.Add().Name = "Mean6"
    columns.Add().Name = "Mean7"
    columns.Add().Name = "D4"
    columns.Add().Name = "UCL_R"
    columns.Add().Name = "LCL_R"
    columns.Add().Name = "A2"
    columns.Add().Name = "UCL_X"
    columns.Add().Name = "LCL_X"
    columns.Add().Name = "Status_X"
    columns.Add().Name = "Status_R"
    columns.Add().Name = "Condition_X"
    columns.Add().Name = "Condition_R"
    columns.Add().Name = "Sorted"
    columns.Add().Name = "indice"
    columns.Add().Name = "nTotal"
    columns.Add().Name = "z"
    columns.Add().Name = "DAcum"
    columns.Add().Name = "LAcum"
    columns.Add().Name = "OrderedDA"
    columns.Add().Name = "LOrdDA"
    columns.Add().Name = "Factor"
    columns.Add().Name = "Termino"
    columns.Add().Name = "Sigma"
    columns.Add().Name = "2A"
    columns.Add().Name = "2AAjusted"
    columns.Add().Name = "P"

    command = f"Sixpack 'CPK' 5; Lspec {l_lmt}; Uspec {u_lmt}; Pooled; AMR; CCRbar; CCSbar; CCAMR; UnBiased; OBiased; Breakout 25; Target {mean}; Toler 6; CStat; Test 1."
    pp = f"Statistics 'CPK'; Mean 'Mean1'; StDeviation 'StDev1'. Let 'PPL' = ('Mean1'- {l_lmt})/((6/2)*'StDev1') \n Let 'PPU' = ({u_lmt}-'Mean1')/((6/2)*'StDev1')"
    columns.Item("Constant4").SetData(0.997503)
    cp = f"Set 'Subgroup' \n 1( 1 : 25 / 1 )5 \n End. Statistics 'CPK'; By 'Subgroup'; Expand; Mean 'Mean2'. Formula 'Numerator' = SUM(('CPK'-'Mean2')^2) \n Formula 'Denominator' = 25*(5-1) \n Formula 'Sp' = SQRT('Numerator'/'Denominator') \n Formula 'SdWithin' = 'Sp'/'Constant4' \n Statistics 'CPK'; Mean 'Mean3'. Formula 'CPL' = ('Mean3'-{l_lmt})/((6/2)*'SdWithin') \n Formula 'CPU' = ({u_lmt}-'Mean3')/((6/2)*'SdWithin')"
    columns.Item("D4").SetData(2.115)
    columns.Item("LCL_R").SetData(0)
    columns.Item("A2").SetData(0.577)
    charts = f"Statistics 'CPK'; \n By 'Subgroup'; \n Expand; \n Range 'Range1'. Statistics 'Mean2' 'Range1'; By 'Subgroup'; GValues 'ByVar4'; Mean 'Mean4'-'Mean5'. Statistics 'Mean4' 'Mean5'; Mean 'Mean6'-'Mean7'. Let 'UCL_R' = 'Mean7' * 'D4'\n Let 'UCL_X' = 'Mean6' + 'A2' * 'Mean7' \n Let 'LCL_X' = 'Mean6' - 'A2' * 'Mean7' \n Formula 'Status_X' = ('Mean4'  > 'UCL_X') Or ('Mean4' < 'LCL_X') \n Formula 'Status_R' = ('Mean5'  > 'UCL_R') Or ('Mean5' < 'LCL_R') \n Formula 'Condition_X' = SUM('Status_X') \n Formula 'Condition_R' = SUM('Status_R')"
    p = f"Sort 'CPK' 'Sorted';By 'CPK'.\nSet 'Indice'\n1( 1 : 125 / 1 )1\nEnd.\nLet 'nTotal' = N('Sorted')\nLet 'z' = ('Sorted'-'Mean1')/'StDev1'\nCDF 'z' 'DAcum';Normal 0.0 1.0.\nLet 'LAcum' = LN('DAcum')\nSort 'DAcum' 'OrderedDA';By 'DAcum';Descending 'DAcum'.\nLet 'LOrdDA' = LN(1-'OrderedDA')\nLet 'Factor' = 2 * 'Indice'-1\nLet 'Termino' = 'Factor' * ( 'LAcum' + 'LOrdDA')\nLet 'Sigma' = SUM('Termino')\nLet '2A' = -'nTotal'-(1/'nTotal')*'Sigma'\nLet '2AAjusted' = '2A'*(1+0.75/'nTotal'+2.25/'nTotal'**2)\nLet 'P' = IF('2AAjusted'>0.3,EXP(1.2937-5.709*'2AAjusted'+0.0186*('2AAjusted'^2)),IF('2AAjusted'>0.340,EXP(0.9177-4.279*'2AAjusted'-1.38*('2AAjusted'^2)),IF('2AAjusted'>0.200,1-EXP(-8.318+42.796*'2AAjusted'-59.938*('2AAjusted'^2)),1-EXP(-13.436+101.14*'2AAjusted'-223.73*('2AAjusted'^2)))))"

    mtb.ActiveProject.ExecuteCommand(command)
    mtb.ActiveProject.ExecuteCommand(pp)
    mtb.ActiveProject.ExecuteCommand(cp)
    mtb.ActiveProject.ExecuteCommand(charts)
    mtb.ActiveProject.ExecuteCommand(p)

    output = mtb.ActiveProject.Commands.Item(1).Outputs.Item(1).Graph
    cur_dir = os.path.dirname(os.path.abspath(__file__))
    save_path = os.path.join(cur_dir, name)
    output.SaveAs(save_path)
    converted_image = convert_image(save_path)

    ppl = float(format(columns.Item("PPL").GetData(1, 1), ".2f"))
    ppu = float(format(columns.Item("PPU").GetData(1, 1), ".2f"))
    if ppl < ppu:
        PPK = ppl
    else:
        PPK = ppu
    
    cpl = float(format(columns.Item("CPL").GetData(1, 1), ".2f"))
    cpu = float(format(columns.Item("CPU").GetData(1, 1), ".2f"))
    if cpl < cpu:
        CPK = cpl
    else:
        CPK = cpu

    p_calc = float(format(columns.Item("P").GetData(1, 1), ".3f"))

    out_x = int(columns.Item("Condition_X").GetData(1, 1))
    out_r = int(columns.Item("Condition_R").GetData(1, 1))
    mtb.Quit()

    return(PPK, CPK, p_calc, out_r, out_x, converted_image)

def imr_estudio(upl, lwl, name):
    pythoncom.CoInitialize()
    try:
        return _imr_estudio(upl, lwl, name)
    finally:
        pythoncom.CoUninitialize()


def _imr_estudio(upl, lwl, name):
    u_lmt = upl
    l_lmt = lwl
    mean = (u_lmt + l_lmt) / 2
    name = name

    mtb = win32com.client.Dispatch("Mtb.Application.1")
    mtb.UserInterface.Visible = False
    mtb.UserInterface.DisplayAlerts = False

    columns = mtb.ActiveProject.ActiveWorksheet.Columns
    column = columns.Add()
    column.Name = "IMR"
    column.SetData(random_gaussian(u_lmt, l_lmt, 50))

    command = "IMRChart 'IMR';Scale 2; LDisplay 1 1 1 0;HDisplay 1 0 0 0;Scale 1;LDisplay 1 1 1 0;HDisplay 1 0 0 0;AMR;RSPAN 2;Test 1 2 3 4 5 6 7 8;DefTest 1 3 2 9 3 6 4 14 5 2 6 4 7 15 8 8;Session;OutLabels;IGraph."
    shifter = "mLag;Root  C1;Lags  1;After;TMethod."
    outs = "Let 'RangoM' = ABS('IMR' - 'IMR_Lag1')\nLet 'B1' = MEAN('IMR')\nLet 'B2' = MEAN('RangoM')\nLet 'B3' = 'B1' + 3 * 'B2' / 1.128\nLet 'B4' = 'B1' - 3 * 'B2' / 1.128\nLet 'B5' = 3.267 * 'B2'\nLet 'OutI' = IF('IMR'>'B3' OR 'IMR'<'B4', 1, 0)\nLet 'OutM' = IF('RangoM'>'B5', 1, 0)\nLet 'TotalI' = SUM('OutI')\nLet 'TotalM' = SUM('OutM')"
    
    mtb.ActiveProject.ExecuteCommand(command)
    mtb.ActiveProject.ExecuteCommand(shifter)
    columns.Add().Name = "RangoM"
    columns.Add().Name = "B1"
    columns.Add().Name = "B2"
    columns.Add().Name = "B3"
    columns.Add().Name = "B4"
    columns.Add().Name = "B5"
    columns.Add().Name = "OutI"
    columns.Add().Name = "OutM"
    columns.Add().Name = "TotalI"
    columns.Add().Name = "TotalM"
    mtb.ActiveProject.ExecuteCommand(outs)

    output = mtb.ActiveProject.Commands.Item(1).Outputs.Item(1).Graph
    cur_dir = os.path.dirname(os.path.abspath(__file__))
    save_path = os.path.join(cur_dir, name)
    output.SaveAs(save_path)
    
    converted_image = convert_image(save_path)

    out_i = int(columns.Item("TotalI").GetData(1, 1))
    out_m = int(columns.Item("TotalM").GetData(1, 1))

    return out_i, out_m, converted_image


#print(_cpk_estudio(0.895, 0.642, "cpk_normalidad.png"))
#print(_imr_estudio(0.895, 0.642, "imr_limits.png"))