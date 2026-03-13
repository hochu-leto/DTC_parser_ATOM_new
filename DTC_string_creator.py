# C:\Users\timofey.inozemtsev\PycharmProjects\DTC_parser_ATOM\venv\Scripts\pyinstaller.exe DTC_string_creator.py -F -n ATOM_DTC_Parser.exe
import os
from tkinter import filedialog
import tkinter as tk
from tkinter.constants import LEFT, Y, RIGHT

from DTC_parser import get_df_from_questionary, dtc_3_byte_to_hex, get_df_from_dtc_layout
from console_colors import TColors

xmlns_xsi = "http://www.w3.org/2001/XMLSchema-instance"
xmlns_xsd = "http://www.w3.org/2001/XMLSchema"
start_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<DTCpool xmlns_xsi="{xmlns_xsi}" xmlns_xsd="{xmlns_xsd}">
'''
end_xml = '</DTCpool>'
XML_FOLDER = 'xml'
os.makedirs(XML_FOLDER, exist_ok=True)
greeting_text = ("Эта утилита парсит DTC из Excel файлов \n"
                 "и сохраняет их в файлы *.xml согласно шаблона.\n"
                 "Всё максимально захардкожено и нет вообще никаких настроек.\n"
                 "Утилита понимает файлы типа 'Diagnostic_Questionnaire'(ищет лист DTC)\n"
                 "либо файлы типа 'DTCs_Layout'(ищет лист DTC_Layout).\n"
                 "Можно скармливать по одному файлу либо загрузить целиком папку с файлами.\n"
                 "Результат будет сохранён в папку 'xml', старые файлы перезаписаны.\n"
                 "Сейчас нужно выбрать откуда будем парсить - из одного файла или всю папку\n\n"
                 "НУЖНО СТАБИЛЬНОЕ ИНТЕРНЕТ СОЕДИНЕНИЕ!!!\n"
                 "Для работы Google-переводчика для перевода описания DTC")
number = 1

ATOM_ECU_code_list = ['A_BD_ADAS_A1F_UDS_1_11', 'A_BD_BCM_A1F_UDS_1_11', 'A_BD_BPM_A1F_UDS_1_11',
                      'A_BD_CGW_A1F_UDS_1_11', 'A_BD_DCMFL_A1F_UDS_1_11', 'A_BD_DCMFR_A1F_UDS_1_11',
                      'A_BD_DCMRL_A1F_UDS_1_11 ', 'A_BD_DCMRR_A1F_UDS_1_11 ', 'A_BD_HLL_A1F_UDS_1_11',
                      'A_BD_HLR_A1F_UDS_1_11 ', 'A_BD_PAT_A1F_UDS_1_11 ', 'A_BD_SCUL_A1F_UDS_1_11 ',
                      'A_BD_SCUR_A1F_UDS_1_11 ', 'A_BD_WCBS1_A1F_UDS_1_11 ', 'A_BD_WCBS2_A1F_UDS_1_11 ',
                      'A_CS_ACU_A1F_UDS_1_11 ', 'A_CS_AVAS_A1F_UDS_1_11 ', 'A_CS_CCU1_A1F_UDS_1_11',
                      'A_CS_CCU2_A1F_UDS_1_11', 'A_CS_EPS_A1F_UDS_1_11 ', 'A_CS_FWA1_A1F_UDS_1_11',
                      'A_CS_FWA2_A1F_UDS_1_11', 'A_CS_HWA_A1F_UDS_1_11', 'A_CS_IBS_A1F_UDS_1_11 ',
                      'A_DZ_BLELH_A1F_UDS_1_11 ', 'A_DZ_BLERH_A1F_UDS_1_11 ', 'A_DZ_BLERR_A1F_UDS_1_11 ',
                      'A_DZ_CBM_A1F_UDS_1_11 ', 'A_DZ_ERA_A1F_UDS_1_11 ', 'A_DZ_NFC_A1F_UDS_1_11 ',
                      'A_DZ_SGW_A1F_UDS_1_11 ', 'A_ET_DIM_A1F_UDS_1_11 ', 'A_ET_HOD_A1F_UDS_1_11 ',
                      'A_ET_HUD_A1F_UDS_1_11 ', 'A_ET_IVI_A1F_UDS_1_11 ', 'A_ET_MFPFC_A1F_UDS_1_11 ',
                      'A_ET_MFPFL_A1F_UDS_1_11 ', 'A_ET_MFPFR_A1F_UDS_1_11 ', 'A_ET_MFPRC_A1F_UDS_1_11 ',
                      'A_ET_MFPRL_A1F_UDS_1_11 ', 'A_ET_MFPRR_A1F_UDS_1_11 ', 'A_ET_NDT_A1F_UDS_1_11 ',
                      'A_ET_SWITCH1_A1F_UDS_1_11 ', 'A_ET_SWITCH2_A1F_UDS_1_11 ', 'A_ET_SWP_A1F_UDS_1_11 ',
                      'A_PW_BMS_A1F_UDS_1_11 ', 'A_PW_EVCOM_A1F_UDS_1_11 ', 'A_PW_HVAC_A1F_UDS_1_11 ',
                      'A_PW_MCU_A1F_UDS_1_11 ', 'A_PW_POD_A1F_UDS_1_11 ', 'A_PW_PRND_A1F_UDS_1_11 ',
                      'A_PW_TCU_A1F_UDS_1_11 ', 'A_PW_VCU_A1F_UDS_1_11 ']


class DTC(object):
    def __init__(self):
        self._hex_code_string = '0x000000'
        self._code = 'P000000'
        self._name_EN = 'Not defined'
        self._name_RU = 'Нет описания'
        self._name_CH = '没有定义的'
        self._xml = ''
        self._repair_desc_en = ''
        self._repair_desc_ru = ''

    @property
    def hex_code_string(self):
        return self._hex_code_string

    @hex_code_string.setter
    def hex_code_string(self, value):
        self._hex_code_string = value

    @property
    def code(self):
        return self._code

    @code.setter
    def code(self, value):
        self._code = value

    @property
    def name_en(self):
        return self._name_EN

    @name_en.setter
    def name_en(self, value:str):
        if '&' in value:
            value = value.replace('&', 'and')
        if '\n' in value:
            value = value.replace('\n', ' ')
        self._name_EN = value

    @property
    def name_ru(self):
        return self._name_RU

    @name_ru.setter
    def name_ru(self, value):
        if '\n' in value:
            value = value.replace('\n', ' ')
        self._name_RU = value

    @property
    def name_ch(self):
        return self._name_CH

    @name_ch.setter
    def name_ch(self, value):
        self._name_CH = value

    @property
    def repair_desc_en(self):
        return self._repair_desc_en

    @repair_desc_en.setter
    def repair_desc_en(self, value: str):
        if '&' in value:
            value = value.replace('&', 'and')
        self._repair_desc_en = value

    @property
    def repair_desc_ru(self):
        return self._repair_desc_ru

    @repair_desc_ru.setter
    def repair_desc_ru(self, value):
        self._repair_desc_ru = value

    @property
    def xml(self):
        self._xml = f'''
                <ecode>{self._hex_code_string}</ecode>
                <titleEN>{self._name_EN}</titleEN>
                <titleRU>{self._name_RU}</titleRU>
                <spn></spn>
                <fmi></fmi>                
                <IgnoreDTCStations></IgnoreDTCStations>
                <RepairActionEN>{self._repair_desc_en}</RepairActionEN>
                <RepairActionRU>{self._repair_desc_ru}</RepairActionRU>
        '''
        return self._xml

    def xml_with_number(self, value):
        xml_number = f'''        <DTC Number="{value}">{self.xml}</DTC>
'''
        return xml_number


def xml_file_writer(file_name: str, line_list) -> None:
    try:
        with open(file_name, "w", encoding='utf-8') as file:
            file.writelines(line_list)
        # print(f'File {file_name} is stored')
        print(f'{TColors.OKCYAN}Файл {file_name} сохранён{TColors.END}')
    except Exception as exception:
        print(f'{TColors.WARNING}При сохранении файла {file_name} что-то пошло не по плану\n'
              f'{str(exception)}{TColors.END}')
        raise exception


def define_file_type(file_name: str):
    try:
        dtc_dataframe = get_df_from_questionary(file_name)
    except UserWarning:
        print(TColors.WARNING + f'Лист "DTC" в файле {file_name} не найден, попробую найти лист "DTC_Layout"' + TColors.END)
        try:
            dtc_dataframe = get_df_from_dtc_layout(file_name)
        except UserWarning as e:
            print(TColors.RED + f'Лист "DTC_Layout" в файле {file_name} не найден, '
                                    'загрузите нормальный файл DTCs_Layout' + TColors.END)
            raise UserWarning(f"Can't determine neither Diagnostic_Questionnaire nor DTCs_Layout in file\n"
                              f" {file_name} " + str(e))
    return dtc_dataframe


def check_file_name(f_location: str) -> str:
    ecu_file_name = 'Undefined'
    if 'ATOM_' in f_location and f_location.count('_') > 2:
        ecu_name = f_location.split('ATOM_')[1].split('_')[0]
        ecu_name_addition = f_location.split('ATOM_')[1].split('_')[1]
        if ecu_name_addition in ['RC', 'FC']:
            ecu_name += ecu_name_addition
    elif '_D' in f_location:
        f_name = f_location.rsplit('/')[-1]
        ecu_name = f_name.split('_D')[0]
    else:
        ecu_name = ''
    if not ecu_name:
        raise UserWarning(f"Can't determine any ECU name from file name {f_location}")
    elif ecu_name == 'T-BOX':
        ecu_name = 'SGW'
    elif ecu_name == 'NFC Tag':
        ecu_name = 'NDT'
    elif ecu_name == 'Switches':
        ecu_name = 'SWITCH1'
    elif ecu_name == 'Switches1':
        ecu_name = 'SWITCH1'
    elif ecu_name == 'Switches2':
        ecu_name = 'SWITCH2'
    elif ecu_name == 'ADCU':
        ecu_name = 'ADAS'
    elif ecu_name == 'EBOX':
        ecu_name = 'ERA'
    elif ecu_name == 'APTC':
        ecu_name = 'HVAC'

    print(ecu_name)
    for e_name in ATOM_ECU_code_list:
        if ecu_name.strip() in e_name:
            ecu_file_name = e_name.strip(' ')
            break
    ecu_file_name += '.xml'
    ecu_file_name = XML_FOLDER + '\\' + ecu_file_name
    return ecu_file_name

def get_list_from_folder():
    from os import walk
    global files
    dir_location = filedialog.askdirectory()
    for (dirpath, dirnames, filenames) in walk(dir_location):
        files.extend(filenames)
        break
    files = list(map(lambda x: dir_location+ '\\' + x, files))
    root.destroy()

def get_list_with_file():
    global files
    file_location = filedialog.askopenfilename(filetypes=[("Excel files", ".xlsx")])
    print(file_location)
    files.append(file_location)
    root.destroy()

if __name__ == '__main__':
    files = []
    VERSION = '1.0.0'
    root = tk.Tk()
    program_name = f"ATOM DTC Parser {VERSION}"
    root.title(program_name)
    root.label = tk.Label(root, text=greeting_text)
    root.label.pack(pady=10, padx=10)
    root.button_folder = tk.Button(root, text="Парсить всю папку", command=get_list_from_folder)
    root.button_folder.pack(side=LEFT, fill=Y, pady=10, padx=10)
    root.button_one_file = tk.Button(root, text="Парсить один файл", command=get_list_with_file)
    root.button_one_file.pack(side=RIGHT, fill=Y, pady=10, padx=10)
    root.mainloop()

    for file in files:
        try:
            print(f'Open file {file}')
            dtc_df = define_file_type(file)
            exit_xml = start_xml
            j = 1
            for dtc in dtc_df.iloc:
                dtc_dict = dtc.to_dict()
                i = DTC()
                i.code = dtc_dict.get('3-Bytes DTC', 'DTC Code is Not Defined')
                i.hex_code_string = dtc_3_byte_to_hex(i.code)
                i.name_en = dtc_dict.get('English', "Description isn't found")
                i.name_ru = dtc_dict.get('Russian', "Описание ошибки не найдено")
                i.name_ch = dtc_dict.get('Chinese', "未找到错误描述")
                i.repair_desc_en = dtc_dict.get('Repair action', '')
                i.repair_desc_ru = dtc_dict.get('Repair action Russian', '')
                exit_xml += i.xml_with_number(j)
                j += 1
            exit_xml += end_xml

            xml_file_writer(check_file_name(file), exit_xml)
        #     mb.showerror(title='Alarm', message=str(ex))
        except UserWarning as uw:
            print(TColors.RED + str(uw) + TColors.END)
            continue
        except FileNotFoundError as fnfe:
            print(TColors.RED + str(fnfe) + TColors.END)
            continue
    input('Для завершения нажмите Enter')
