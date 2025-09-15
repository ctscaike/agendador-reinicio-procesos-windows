import sys
import json
import time
import logging
import win32service
import win32serviceutil
import schedule
import threading
from datetime import datetime
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                             QLineEdit, QPushButton, QTimeEdit, QListWidget, QMessageBox, QListWidgetItem)
from PyQt5.QtCore import QTime, Qt

# Configuração de logging
logging.basicConfig(filename='reinicializacao_servicos.log', level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s')

# Caminho do arquivo JSON
ARQUIVO_CONFIG = 'agenda_servicos.json'

class ReinicializadorServicos(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Reinicializador de Serviços - @ctscaike")
        self.setGeometry(100, 100, 600, 400)
        self.agendamentos = self.carregar_config()
        self.init_ui()
        self.iniciar_agendador()

    def init_ui(self):
        # Layout principal
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.layout = QVBoxLayout(self.central_widget)

        # Campo para nome do serviço
        self.entrada_servico = QLineEdit()
        self.entrada_servico.setPlaceholderText("Digite o nome do serviço (ex: wuauserv)")
        self.layout.addWidget(self.entrada_servico)

        # Seleção múltipla de dias da semana
        self.lista_dias = QListWidget()
        dias = ['Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado', 'Domingo']
        for dia in dias:
            item = QListWidgetItem(dia)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.lista_dias.addItem(item)
        self.layout.addWidget(self.lista_dias)

        # Seleção de horário
        self.entrada_horario = QTimeEdit()
        self.entrada_horario.setDisplayFormat("HH:mm")
        self.layout.addWidget(self.entrada_horario)

        # Botões
        layout_botoes = QHBoxLayout()
        self.botao_adicionar = QPushButton("Adicionar Agendamento")
        self.botao_adicionar.clicked.connect(self.adicionar_agendamento)
        layout_botoes.addWidget(self.botao_adicionar)

        self.botao_alterar = QPushButton("Alterar Agendamento")
        self.botao_alterar.clicked.connect(self.alterar_agendamento)
        layout_botoes.addWidget(self.botao_alterar)

        self.botao_remover = QPushButton("Remover Agendamento")
        self.botao_remover.clicked.connect(self.remover_agendamento)
        layout_botoes.addWidget(self.botao_remover)
        self.layout.addLayout(layout_botoes)

        # Lista de agendamentos
        self.lista_agendamentos = QListWidget()
        self.layout.addWidget(self.lista_agendamentos)
        self.atualizar_lista_agendamentos()

    def carregar_config(self):
        try:
            with open(ARQUIVO_CONFIG, 'r') as f:
                return json.load(f)
        except FileNotFoundError:
            return []

    def salvar_config(self):
        with open(ARQUIVO_CONFIG, 'w') as f:
            json.dump(self.agendamentos, f, indent=4)
        self.limpar_agendador()
        for ag in self.agendamentos:
            self.agendar_reinicio_servico(ag['service'], ag['dias'], ag['horario'])

    def adicionar_agendamento(self):
        nome_servico = self.entrada_servico.text().strip()
        horario_str = self.entrada_horario.time().toString("HH:mm")
        dias_selecionados = [self.lista_dias.item(i).text() for i in range(self.lista_dias.count()) 
                             if self.lista_dias.item(i).checkState() == Qt.Checked]

        if not nome_servico or not dias_selecionados:
            QMessageBox.warning(self, "Erro", "Preencha o nome do serviço e selecione pelo menos um dia!")
            return

        # Verificar se o serviço existe
        try:
            win32serviceutil.QueryServiceStatus(nome_servico)
        except:
            QMessageBox.warning(self, "Erro", f"Serviço '{nome_servico}' não encontrado!")
            return

        novo_ag = {
            'service': nome_servico,
            'horario': horario_str,
            'dias': dias_selecionados
        }

        linha_atual = self.lista_agendamentos.currentRow()
        if linha_atual >= 0:
            self.agendamentos[linha_atual] = novo_ag
            mensagem = "Agendamento alterado!"
        else:
            self.agendamentos.append(novo_ag)
            mensagem = "Agendamento adicionado!"

        self.salvar_config()
        self.atualizar_lista_agendamentos()
        self.lista_agendamentos.setCurrentRow(-1)
        self.entrada_servico.clear()
        self.entrada_horario.setTime(QTime(0, 0))
        for i in range(self.lista_dias.count()):
            self.lista_dias.item(i).setCheckState(Qt.Unchecked)
        self.botao_adicionar.setText("Adicionar Agendamento")
        QMessageBox.information(self, "Sucesso", mensagem)

    def remover_agendamento(self):
        linha_atual = self.lista_agendamentos.currentRow()
        if linha_atual >= 0:
            del self.agendamentos[linha_atual]
            self.salvar_config()
            self.atualizar_lista_agendamentos()
            self.lista_agendamentos.setCurrentRow(-1)
            self.botao_adicionar.setText("Adicionar Agendamento")
            QMessageBox.information(self, "Sucesso", "Agendamento removido!")

    def alterar_agendamento(self):
        linha_atual = self.lista_agendamentos.currentRow()
        if linha_atual < 0:
            QMessageBox.warning(self, "Erro", "Selecione um agendamento para alterar!")
            return

        ag = self.agendamentos[linha_atual]
        self.entrada_servico.setText(ag['service'])
        horario = QTime.fromString(ag['horario'], "HH:mm")
        self.entrada_horario.setTime(horario)

        # Desmarcar todos os dias
        for i in range(self.lista_dias.count()):
            self.lista_dias.item(i).setCheckState(Qt.Unchecked)

        # Marcar os dias do agendamento
        for dia in ag['dias']:
            for i in range(self.lista_dias.count()):
                if self.lista_dias.item(i).text() == dia:
                    self.lista_dias.item(i).setCheckState(Qt.Checked)
                    break

        self.botao_adicionar.setText("Salvar Alterações")

    def atualizar_lista_agendamentos(self):
        self.lista_agendamentos.clear()
        for ag in self.agendamentos:
            dias_str = ', '.join(ag['dias'])
            self.lista_agendamentos.addItem(f"{ag['service']} - Dias: {dias_str} às {ag['horario']}")

    def reiniciar_servico(self, nome_servico):
        try:
            # Reiniciar o serviço
            win32serviceutil.RestartService(nome_servico)
            logging.info(f"Serviço {nome_servico} reiniciado com sucesso.")
            
            # Verificar após 30 segundos
            time.sleep(30)
            if self.esta_servico_executando(nome_servico):
                logging.info(f"Serviço {nome_servico} está em execução após reinício.")
            else:
                logging.error(f"Serviço {nome_servico} não está em execução após 30s.")
                self.mostrar_alerta(f"Serviço {nome_servico} não está em execução após reinício!")
        except Exception as e:
            logging.error(f"Erro ao reiniciar serviço {nome_servico}: {str(e)}")
            self.mostrar_alerta(f"Erro ao reiniciar {nome_servico}: {str(e)}")

    def esta_servico_executando(self, nome_servico):
        try:
            _, estado, _, _, _, _, _ = win32serviceutil.QueryServiceStatus(nome_servico)
            return estado == win32service.SERVICE_RUNNING
        except:
            return False

    def mostrar_alerta(self, mensagem):
        # Mostrar alerta na GUI (executado na thread principal)
        def alerta():
            QMessageBox.critical(self, "Erro", mensagem)
        QApplication.instance().invokeLater(alerta)

    def agendar_reinicio_servico(self, nome_servico, dias, horario):
        # Mapear dias da semana para o módulo schedule
        mapeamento_dias = {
            'Segunda': schedule.every().monday,
            'Terça': schedule.every().tuesday,
            'Quarta': schedule.every().wednesday,
            'Quinta': schedule.every().thursday,
            'Sexta': schedule.every().friday,
            'Sábado': schedule.every().saturday,
            'Domingo': schedule.every().sunday
        }
        for dia in dias:
            mapeamento_dias[dia].at(horario).do(self.reiniciar_servico, nome_servico)

    def limpar_agendador(self):
        schedule.jobs.clear()

    def iniciar_agendador(self):
        self.limpar_agendador()
        for ag in self.agendamentos:
            self.agendar_reinicio_servico(ag['service'], ag['dias'], ag['horario'])

        # Iniciar o agendador em uma thread separada
        def executar_agendador():
            while True:
                schedule.run_pending()
                time.sleep(1)

        thread_agendador = threading.Thread(target=executar_agendador, daemon=True)
        thread_agendador.start()

def main():
    app = QApplication(sys.argv)
    janela = ReinicializadorServicos()
    janela.show()
    sys.exit(app.exec_())

if __name__ == '__main__':
    main()