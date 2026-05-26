import openpyxl
from plyer import notification
from datetime import datetime

# Mapeamento do dia da semana em português
DIAS = {
    0: "Segunda",
    1: "Terça",
    2: "Quarta",
    3: "Quinta",
    4: "Sexta",
    5: "Sábado",
    6: "Domingo"
}

def carregar_tarefas(caminho="tarefas.xlsx"):
    wb = openpyxl.load_workbook(caminho)
    ws = wb.active
    tarefas = []
    for linha in ws.iter_rows(min_row=2, values_only=True):
        tarefa, categoria, dia_semana, concluido = linha
        tarefas.append({
            "tarefa": tarefa,
            "categoria": categoria,
            "dia_semana": dia_semana,
            "concluido": concluido
        })
    return tarefas

def filtrar_tarefas_do_dia(tarefas):
    hoje = DIAS[datetime.today().weekday()]
    return [
        t for t in tarefas
        if t["dia_semana"] == hoje and t["concluido"] == "Não"
    ]

def notificar(tarefas_do_dia):
    if not tarefas_do_dia:
        notification.notify(
            title="📚 Checklist de Estudos",
            message="Nenhuma tarefa pendente para hoje. Bom descanso!",
            timeout=10
        )
        return

    mensagem = "\n".join(
        f"• [{t['categoria']}] {t['tarefa']}"
        for t in tarefas_do_dia
    )

    notification.notify(
        title=f"📚 Estudos de hoje — {len(tarefas_do_dia)} tarefa(s)",
        message=mensagem,
        timeout=15
    )

if __name__ == "__main__":
    tarefas = carregar_tarefas()
    tarefas_do_dia = filtrar_tarefas_do_dia(tarefas)
    notificar(tarefas_do_dia)
    print(f"Notificação enviada — {len(tarefas_do_dia)} tarefa(s) para hoje.")