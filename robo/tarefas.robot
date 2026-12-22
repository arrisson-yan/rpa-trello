*** Settings ***
Documentation    Lê as tarefas de um quadro do Trello app e gera uma planilha
Library          RPA.Browser.Selenium
Library          RPA.Tables
Library          RPA.Excel.Files
Task Teardown    Close All Browsers

*** Variables ***
${URL}           http://localhost:3000
${QUADRO}        Projeto RPA
@{COLUNAS}       Lista    Tarefa    Prazo    Status

*** Tasks ***
Exportar tarefas do quadro
    Abrir o quadro    ${QUADRO}
    ${tarefas}=    Coletar tarefas do quadro
    Salvar em Excel    ${tarefas}

*** Keywords ***
Abrir o quadro
    [Arguments]    ${nome}
    ${options}=    Evaluate    selenium.webdriver.ChromeOptions()    modules=selenium.webdriver
    Call Method    ${options}    add_argument    --headless
    Call Method    ${options}    add_argument    --no-sandbox
    Call Method    ${options}    add_argument    --disable-dev-shm-usage
    Call Method    ${options}    add_argument    --disable-gpu
    Call Method    ${options}    add_argument    --user-data-dir\=/tmp/chrome
    Create Webdriver    Chrome    options=${options}
    Go To    ${URL}
    Wait Until Element Is Visible    css:[data-testid="board-item"]
    Click Element    xpath://div[@data-testid="board-item"][.//h2[normalize-space()="${nome}"]]
    Wait Until Element Is Visible    css:[data-testid="list"]    timeout=20s
    Wait Until Page Does Not Contain    Loading cards    timeout=20s

Coletar tarefas do quadro
    ${linhas}=    Create List
    ${listas}=    Get WebElements    css:[data-testid="list"]
    FOR    ${lista}    IN    @{listas}
        ${nome_lista}=    Get Text    css:[data-testid="list-name"]    parent=${lista}
        ${cards}=    Get WebElements    css:[data-testid="card"]    parent=${lista}
        FOR    ${card}    IN    @{cards}
            ${titulo}=    Get Text    ${card}
            &{linha}=    Create Dictionary
            ...    Lista=${nome_lista}
            ...    Tarefa=${titulo}
            ...    Prazo=
            ...    Status=${nome_lista}
            Append To List    ${linhas}    ${linha}
        END
    END
    ${tabela}=    Create Table    ${linhas}    columns=${COLUNAS}
    RETURN    ${tabela}

Salvar em Excel
    [Arguments]    ${tarefas}
    Create Workbook    saida/tarefas.xlsx
    Append Rows To Worksheet    ${tarefas}    header=True
    Save Workbook
    Close Workbook
