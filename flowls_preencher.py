import subprocess
import sys

# Instala dependências automaticamente
subprocess.check_call([sys.executable, "-m", "pip", "install", "playwright", "openpyxl"], stdout=subprocess.DEVNULL)
subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"], stdout=subprocess.DEVNULL)

from playwright.sync_api import sync_playwright
import openpyxl
import time

PLANILHA = "processos.xlsx"  # coloque no mesmo diretório do script
BASE_URL = "https://flowls.app/operations/kanban/69/processes/{id}"

def preencher_referencia(page, processo_id, ref_flowls, referencia):
    url = BASE_URL.format(id=processo_id)
    print(f"Abrindo {ref_flowls} ({processo_id})...")
    page.goto(url)
    page.wait_for_load_state("networkidle")

    # Acha a seção Trading Company e o campo Referência ao lado
    # O campo fica dentro da seção "Trading Company"
    try:
        # Localiza o label "Trading Company" e pega o input de referência ao lado
        trading_section = page.locator("text=Trading Company").first
        trading_section.wait_for(timeout=10000)

        # Pega todos os inputs de Referência na página — o da Trading Company é o segundo
        ref_inputs = page.locator("input[placeholder='Referência']")
        count = ref_inputs.count()

        # O campo referência da Trading Company fica após o da Trading dropdown
        # Geralmente é o segundo campo "Referência" na página
        target_input = None
        for i in range(count):
            inp = ref_inputs.nth(i)
            # Verifica se está visível e próximo da seção Trading Company
            if inp.is_visible():
                target_input = inp
                # Vamos pegar o segundo que aparecer (Trading Company)
                if i == 1:
                    break

        if target_input is None:
            print(f"  ERRO: campo Referência não encontrado para {ref_flowls}")
            return False

        target_input.click()
        target_input.triple_click()
        target_input.fill(referencia)
        print(f"  Preenchido: {referencia}")

        # Clica em Salvar Alterações
        save_btn = page.locator("button:has-text('Salvar Alterações')")
        save_btn.click()
        page.wait_for_load_state("networkidle")
        print(f"  Salvo!")
        time.sleep(1)
        return True

    except Exception as e:
        print(f"  ERRO em {ref_flowls}: {e}")
        return False

def main():
    wb = openpyxl.load_workbook(PLANILHA)
    ws = wb.active

    # Espera colunas: A=ID, B=Ref Flowls, C=Referência a preencher
    linhas = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1] and row[2]:
            linhas.append((str(row[0]), str(row[1]), str(row[2])))

    print(f"{len(linhas)} processos encontrados na planilha\n")

    with sync_playwright() as p:
        # Usa perfil do Chrome já logado no Windows
        import os
        user_data = os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\User Data")

        browser = p.chromium.launch_persistent_context(
            user_data_dir=user_data,
            channel="chrome",
            headless=False,
            args=["--profile-directory=Default"]
        )
        page = browser.pages[0] if browser.pages else browser.new_page()

        sucesso = 0
        falha = 0
        for processo_id, ref_flowls, referencia in linhas:
            ok = preencher_referencia(page, processo_id, ref_flowls, referencia)
            if ok:
                sucesso += 1
            else:
                falha += 1

        browser.close()

    print(f"\nConcluído: {sucesso} salvos, {falha} com erro")

if __name__ == "__main__":
    main()
