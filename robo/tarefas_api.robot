*** Settings ***
Documentation     Lê as tarefas do Trello app direto dos dados e gera a planilha em Excel.
Library           RPA.Tables
Library           RPA.Excel.Files
Library           Collections

*** Variables ***
${DB_PATH}        ../trelloapp/backend/data/database.json
${QUADRO}         Projeto RPA
@{COLUNAS}        Lista    Tarefa    Prazo    Status

*** Tasks ***
Exportar tarefas do quadro
    ${tarefas}=    Coletar tarefas do banco
    Salvar em Excel    ${tarefas}

*** Keywords ***
Coletar tarefas do banco
    ${db}=    Evaluate    json.loads(open($DB_PATH, encoding='utf-8').read())    modules=json
    ${tabela}=    Create Table    columns=${COLUNAS}
    ${boards}=    Set Variable    ${db['boards']}
    ${lists}=    Set Variable    ${db['lists']}
    ${cards}=    Set Variable    ${db['cards']}
    ${board_id}=    Set Variable    ${None}
    FOR    ${b}    IN    @{boards}
        IF    $b.get('name') == $QUADRO
            ${board_id}=    Set Variable    ${b['id']}
        END
    END
    ${map_listas}=    Create Dictionary
    FOR    ${l}    IN    @{lists}
        IF    $board_id == None or str($l.get('boardId')) == str($board_id)
            ${lid_str}=    Convert To String    ${l['id']}
            Set To Dictionary    ${map_listas}    ${lid_str}=${l['name']}
        END
    END
    FOR    ${c}    IN    @{cards}
        ${lid_str}=    Convert To String    ${c.get('listId')}
        IF    $lid_str in $map_listas
            ${nome_lista}=    Get From Dictionary    ${map_listas}    ${lid_str}
            ${tarefa}=    Evaluate    $c.get('name') or $c.get('title') or ''
            ${prazo}=    Evaluate    $c.get('deadline') or $c.get('dueDate') or ''
            ${concluida}=    Evaluate    bool($c.get('completed'))
            ${status}=    Set Variable If    ${concluida}    Concluída    Pendente
            ${linha}=    Create Dictionary    Lista=${nome_lista}    Tarefa=${tarefa}    Prazo=${prazo}    Status=${status}
            Add Table Row    ${tabela}    ${linha}
        END
    END
    RETURN    ${tabela}

Salvar em Excel
    [Arguments]    ${tabela}
    Create Workbook    ${OUTPUT DIR}${/}tarefas.xlsx
    Rename Worksheet    Sheet    Tarefas
    Append Rows To Worksheet    ${tabela}    name=Tarefas    header=${TRUE}
    Save Workbook
