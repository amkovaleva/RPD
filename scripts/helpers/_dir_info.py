import os

from config import Z_DRIVE_NIR_CORE, Z_DRIVE_PRACTICE_CORE, KONTINGENT_FILE_PATH

DIR_PRACTICE_CORE = Z_DRIVE_PRACTICE_CORE
DIR_NIR_CORE = Z_DRIVE_NIR_CORE

PRACTICES_2_SEM = {
    'ИБ-41БО': ['Преддипломная практика', 'Эксплуатационная практика'],
    'ИБМ-21МО': ['Преддипломная практика', 'Проектно-технологическая практика'],
    'МКН-21МО': ['Научно-исследовательская работа', 'НИР (получение первичных навыков НИР)'],
    'МКН-41БО': ['Научно-исследовательская работа', 'НИР (получение первичных навыков НИР)'],
    'ПМИ-21МО': ['Научно-исследовательская работа', 'Практика по получению проф. умений и опыта проф. деятельности',
                 'Преддипломная практика'],
    'ПМИ-41БО': ['Научно-исследовательская работа', 'Практика по получению проф. умений и опыта проф. деятельности'],
    'ПМИ-42БО': ['Научно-исследовательская работа', 'Практика по получению проф. умений и опыта проф. деятельности'],
    'ПМИ-43БО': ['Научно-исследовательская работа', 'Практика по получению проф. умений и опыта проф. деятельности'],
    'ИБ-31БО': ['Исследовательская практика'],
    'ИБМ-11МО': ['Научно-исследовательская работа'],
    'КБ-31СО': ['Научно-исследовательская работа'],
    'КБ-41СО': ['Научно-исследовательская работа'],
    'КБ-51СО': ['Научно-исследовательская работа', 'Практика по получению проф. умений и опыта проф. деятельности'],
    'МКН-11БО': ['НИР (получение первичных навыков НИР)'],
    'МКН-31БО': ['НИР (получение первичных навыков НИР)'],
    'МКН-11МО': ['НИР (получение первичных навыков НИР)'],
    'ПМИ-11БО': ['Практика по получению первичных проф. умений и навыков'],
    'ПМИ-12БО': ['Практика по получению первичных проф. умений и навыков'],
    'ПМИ-13БО': ['Практика по получению первичных проф. умений и навыков'],
    'ПМИ-11МО': ['Технологическая (проектно-технологическая) практика', 'Научно-исследовательская работа'],
    'ПМИ-31БО': ['НИР (получение первичных навыков НИР)'],
    'ПМИ-32БО': ['НИР (получение первичных навыков НИР)'],
    'ПМИ-33БО': ['НИР (получение первичных навыков НИР)'],
}

PRACTICES_1_SEM = {
    'ИБ-21БО': ['Ознакомительная практика'],
    'ИБ-31БО': ['Технологическая практика'],
    'ИБ-32БО': ['Технологическая практика'],
    'ИБМ-11МО': ['Научно-исследовательская работа'],
    'ИБМ-21МО': ['Педагогическая практика', 'Научно-исследовательская работа'],
    'КБ-21СО': ['Ознакомительная практика'],
    'КБ-61СО': ['Преддипломная практика'],
    'ПМИ-11МО': ['Технологическая (проектно-технологическая) практика'],
    'ПМИ-21МО': ['Научно-исследовательская работа'],
}
NIRS_1_SEM = ['КБ-61СО']
NIRS_2_SEM = ['ПМИ-31БО', 'ПМИ-32БО','ПМИ-33БО', 'КБ-31СО', 'КБ-41СО',  'ИБ-31БО', 'МКН-31БО']

PRACTICES = PRACTICES_2_SEM
NIR_GROUPS = NIRS_2_SEM
PRACTIC_GROUPS = PRACTICES.keys()



def make_directories_in_I():
    groups = NIR_GROUPS + list(PRACTIC_GROUPS)
    #groups = ['ИБ-32БО']
    st_file_rows = []
    for group in groups:
        students, st_file_rows = get_students_in_group(group, st_file_rows)
        group_dirs = get_group_dirs(group)
        for group_dir in group_dirs:
            if not os.path.exists(group_dir):
                os.makedirs(group_dir)
            for student in students:
                student_dir = os.path.join(group_dir, student)
                if not os.path.exists(student_dir):
                    os.makedirs(student_dir)



def get_group_dirs(group):
    dirs = []
    if group in NIR_GROUPS:
        dirs.append(os.path.join(DIR_NIR_CORE, group))
    if group in PRACTIC_GROUPS:
        for practice in PRACTICES[group]:
            dirs.append(os.path.join(DIR_PRACTICE_CORE, group, practice))
    return dirs


def get_students_in_group(group, file_lines=None):
    if file_lines is None:
        file_lines = []
    students = []
    if not file_lines and KONTINGENT_FILE_PATH:
        file = None
        try:
            file = open(KONTINGENT_FILE_PATH, 'r', encoding='utf-8')
            file_lines = file.readlines()
            if file:
                file.close()
        except Exception as inst:
            print(inst)
            if file:
                file.close()
    for line in file_lines:
        st_info = line.split()
        st_group = st_info.pop()
        if st_group == group:
            students.append(" ".join(st_info))
    return students, file_lines
