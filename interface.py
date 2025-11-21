import sys
import math
import os
import json
import time
import threading
import re
import sqlite3
import requests
import unicodedata
import pandas as pd
import qrcode
import pytz
from datetime import datetime, timedelta
from pprint import pprint

# Importações PySide6
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                               QHBoxLayout, QPushButton, QLineEdit, QLabel, 
                               QTabWidget, QTableWidget, QTableWidgetItem, 
                               QHeaderView, QAbstractItemView, QDialog, 
                               QFormLayout, QGroupBox, QMessageBox, QCompleter,
                               QFrame, QSizePolicy, QGridLayout, QScrollArea)
from PySide6.QtCore import Qt, QTimer, QSize, Signal, Slot, QObject, QThread
from PySide6.QtGui import QIcon, QFont, QColor, QAction

# Importações Específicas de Windows/Hardware
from PIL import Image, ImageWin
import win32print
import win32ui

# --- CONSTANTES E VARIÁVEIS GLOBAIS ---
PESO_LABEL      = "Peso (KG)"
TAMBORES_LABEL  = "Tambores"
APP_VERSION = "2.9.3" # Versão High-DPI e Anti-aliasing
DATABASE_NAME = "cache.db"
SCHEDULED_HOURS = [6, 14, 22]

data_atual = datetime.now()
data_formatada = data_atual.strftime("%d/%m/%Y")

# --- ESTILOS VISUAIS CLARO (QSS) - TEMA PADRÃO ---
# Alterações: outline: 0 para remover serrilhado, bordas de 1px para suavidade.
LIGHT_STYLESHEET = """
/* Estilo Global */
QMainWindow, QDialog {
    background-color: #F8F9FA;
}

/* Abas */
QTabWidget::pane {
    border: 1px solid #E5E7EB;
    background: #FFFFFF;
    border-radius: 8px;
    margin-top: 2px;
}
QTabBar::tab {
    background: #F3F4F6;
    color: #4B5563;
    padding: 10px 24px;
    font-size: 13px;
    font-weight: 600;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    border: 1px solid transparent;
}
QTabBar::tab:selected {
    background: #A31D1D;
    color: white;
    border-bottom: 1px solid #A31D1D;
}
QTabBar::tab:hover:!selected {
    background: #E5E7EB;
    color: #1F2937;
}

/* Botões */
QPushButton {
    background-color: #A31D1D;
    color: white;
    font-weight: 600;
    font-size: 13px;
    border-radius: 6px;
    padding: 10px 20px;
    border: none;
    min-height: 38px;
}
QPushButton:hover {
    background-color: #C02828;
}
QPushButton:pressed {
    background-color: #751212;
}
QPushButton:disabled {
    background-color: #D1D5DB;
    color: #9CA3AF;
}

/* Campos de Texto */
QLineEdit {
    padding: 8px 12px;
    border: 1px solid #D1D5DB;
    border-radius: 6px;
    font-size: 13px;
    color: #1F2937;
    background-color: white;
    min-height: 36px;
}
QLineEdit:read-only {
    background-color: #F9FAFB; 
    color: #4B5563;
    border: 1px solid #E5E7EB;
    font-weight: 500;
}
QLineEdit:focus {
    border: 2px solid #A31D1D;
    background-color: #FFFBFB;
}
QLineEdit:hover:!read-only {
    border-color: #9CA3AF;
}

/* Tabelas - REMOÇÃO DE SERRILHADO */
QTableWidget {
    font-size: 13px;
    alternate-background-color: #F9FAFB;
    selection-background-color: #FEE2E2;
    selection-color: #991B1B;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    gridline-color: #F3F4F6;
    outline: 0; /* Remove a linha pontilhada serrilhada */
}
QTableWidget::item {
    padding: 8px;
    border: none;
}
QTableWidget::item:selected {
    background-color: #FEE2E2;
    color: #991B1B;
    border: none;
}
QTableWidget::item:focus {
    outline: none;
    border: none;
}
QHeaderView::section {
    background-color: #A31D1D;
    color: white;
    padding: 10px;
    font-size: 12px;
    font-weight: 600;
    border: none;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}

/* Grupos */
QGroupBox {
    font-weight: 600;
    font-size: 13px;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    margin-top: 16px;
    padding-top: 16px;
    padding-bottom: 10px;
    background-color: white;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 15px;
    padding: 0 8px;
    color: #A31D1D;
    font-weight: 700;
    font-size: 14px;
}

/* Labels */
QLabel {
    font-size: 13px;
    color: #374151;
    font-weight: 500;
}

/* ScrollArea */
QScrollArea {
    border: none;
    background-color: transparent;
}
"""

# --- ESTILOS VISUAIS ESCURO (QSS) - TEMA DARK ---
DARK_STYLESHEET = """
/* Estilo Global */
QMainWindow, QDialog {
    background-color: #1E1E1E; /* Fundo Escuro */
    color: #E0E0E0;
}

/* Abas */
QTabWidget::pane {
    border: 1px solid #3A3A3A; /* Borda Escura Suave */
    background: #2D2D30;
    border-radius: 8px;
    margin-top: 2px;
}
QTabBar::tab {
    background: #3A3A3A;
    color: #E0E0E0;
    padding: 10px 24px;
    font-size: 13px;
    font-weight: 600;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    border: 1px solid transparent;
}
QTabBar::tab:selected {
    background: #A31D1D; 
    color: white;
    border-bottom: 1px solid #A31D1D;
}
QTabBar::tab:hover:!selected {
    background: #4A4A4A;
    color: #FFFFFF;
}

/* Botões */
QPushButton {
    background-color: #A31D1D;
    color: white;
    font-weight: 600;
    font-size: 13px;
    border-radius: 6px;
    padding: 10px 20px;
    border: none;
    min-height: 38px;
}
QPushButton:hover {
    background-color: #C02828;
}
QPushButton:pressed {
    background-color: #751212;
}
QPushButton:disabled {
    background-color: #4A4A4A; 
    color: #9CA3AF;
}

/* Campos de Texto */
QLineEdit {
    padding: 8px 12px;
    border: 1px solid #3A3A3A;
    border-radius: 6px;
    font-size: 13px;
    color: #E0E0E0;
    background-color: #2D2D30; 
    min-height: 36px;
}
QLineEdit:read-only {
    background-color: #3A3A3A; 
    color: #B0B0B0;
    border: 1px solid #3A3A3A;
    font-weight: 500;
}
QLineEdit:focus {
    border: 2px solid #A31D1D;
    background-color: #252526; 
}
QLineEdit:hover:!read-only {
    border-color: #5A5A5A;
}

/* Tabelas - REMOÇÃO DE SERRILHADO */
QTableWidget {
    font-size: 13px;
    alternate-background-color: #2D2D30; 
    selection-background-color: #751212; 
    selection-color: #FFFFFF;
    border: 1px solid #3A3A3A;
    border-radius: 8px;
    gridline-color: #3A3A3A;
    background-color: #1E1E1E;
    outline: 0; /* Remove linha pontilhada */
}
QTableWidget::item {
    padding: 8px;
    color: #E0E0E0;
    border: none;
}
QTableWidget::item:selected {
    background-color: #751212;
    border: none;
}
QTableWidget::item:focus {
    outline: none;
    border: none;
}
QHeaderView::section {
    background-color: #A31D1D;
    color: white;
    padding: 10px;
    font-size: 12px;
    font-weight: 600;
    border: none;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}

/* Grupos */
QGroupBox {
    font-weight: 600;
    font-size: 13px;
    border: 1px solid #3A3A3A;
    border-radius: 8px;
    margin-top: 16px;
    padding-top: 16px;
    padding-bottom: 10px;
    background-color: #2D2D30; 
    color: #E0E0E0;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 15px;
    padding: 0 8px;
    color: #A31D1D;
    font-weight: 700;
    font-size: 14px;
}

/* Labels */
QLabel {
    font-size: 13px;
    color: #E0E0E0;
    font-weight: 500;
}

/* ScrollArea */
QScrollArea {
    border: none;
    background-color: transparent;
}

/* Campo de Peso especial (para manter visível) */
OrderDetailsDialog QLineEdit[style*="font-weight: bold; font-size: 18px;"] {
    color: #FFC107; 
    border: 2px solid #FFC107;
    background-color: #2D2D30;
}
"""

# --- SISTEMA DE SINAIS ---
class WorkerSignals(QObject):
    finished = Signal()
    error = Signal(str)
    result = Signal(object)
    data_updated = Signal()

global_signals = WorkerSignals()

# --- LÓGICA DE NEGÓCIO ---

def init_db():
    conn = sqlite3.connect(DATABASE_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS ordens (
            NrOrdem TEXT PRIMARY KEY, Qtd REAL, SKU TEXT, DtPedido TEXT,
            Cliente TEXT, Maquina TEXT, PedidoEspecial TEXT, MetrosEstimados REAL, Caixa TEXT
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS gramaturas (
            ArtigoCompleto TEXT PRIMARY KEY, Gramatura REAL, CdMae INTEGER
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS operadores (
            Matricula TEXT PRIMARY KEY, Operador TEXT
        )
    """)
    conn.commit()
    conn.close()

def _save_ordens_data(data):
    try:
        conn = sqlite3.connect(DATABASE_NAME)
        cursor = conn.cursor()
        for item in data:
            metros_estimados = item.get("MetrosEstimados")
            try:
                metros_estimados = float(str(metros_estimados).replace(',', '.'))
            except (ValueError, TypeError):
                metros_estimados = 0.0
            cursor.execute("""
                REPLACE INTO ordens (NrOrdem, Qtd, SKU, DtPedido, Cliente, Maquina, PedidoEspecial, MetrosEstimados, Caixa)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (item.get("NrOrdem"), item.get("Qtd"), item.get("SKU"), item.get("DtPedido"), 
                  item.get("Cliente"), item.get("Maquina"), item.get("PedidoEspecial"), 
                  metros_estimados, item.get("Caixa")))
        conn.commit()
        conn.close()
    except Exception as e:
        print(f"Erro salvar cache ordens: {e}")

def fetch_and_update_ordens_cache():
    try:
        base_url = "http://168.190.90.2:5000//consulta/tinturariaDados"
        response = requests.get(base_url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            if data and isinstance(data, list):
                _save_ordens_data(data)
                return True
    except Exception as e:
        print(f"Erro update ordens: {e}")
    return False

def fetch_and_update_operadores_cache():
    try:
        base_url = "http://168.190.90.2:5000//consulta/operador"
        response = requests.get(base_url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            if isinstance(data, list) and data:
                conn = sqlite3.connect(DATABASE_NAME)
                cursor = conn.cursor()
                cursor.execute("DELETE FROM operadores")
                for item in data:
                    cursor.execute("REPLACE INTO operadores (Matricula, Operador) VALUES (?, ?)", 
                                   (str(item.get("Matricula")).strip(), item.get("Operador")))
                conn.commit()
                conn.close()
                return True
    except Exception as e:
        print(f"Erro update operadores: {e}")
    return False

def run_periodic_ordens_update():
    time.sleep(5)
    fetch_and_update_ordens_cache()
    while True:
        try:
            time.sleep(3600) 
            now = datetime.now().hour
            if now in SCHEDULED_HOURS:
                 fetch_and_update_ordens_cache()
        except Exception:
            time.sleep(60)

def run_periodic_operadores_update():
    time.sleep(10)
    fetch_and_update_operadores_cache()
    while True:
        try:
            time.sleep(3600 * 4)
            fetch_and_update_operadores_cache()
        except Exception:
            time.sleep(60)

def dividir_artigo_cor(texto_completo):
    if not texto_completo: return "", ""
    cores = ['preto', 'branco', 'azul', 'vermelho', 'verde', 'amarelo', 'cinza', 'rosa', 'roxo', 'laranja', 'marrom', 'bege', 'nude', 'cru', 'natural', 'colorido', 'estampado']
    texto_lower = texto_completo.lower()
    padrao_medida = r'(.*?)\s*(\d*\s*(?:mm|cm))\s+(.+)'
    match_medida = re.search(padrao_medida, texto_completo, re.IGNORECASE)
    if match_medida:
        return f"{match_medida.group(1).strip()} {match_medida.group(2).strip()}", match_medida.group(3).strip()
    for cor_palavra in cores:
        if cor_palavra in texto_lower:
            pos = texto_lower.find(cor_palavra)
            return texto_completo[:pos].strip(), texto_completo[pos:].strip()
    if ' - ' in texto_completo:
        parts = texto_completo.split(' - ')
        return parts[0], parts[1] if len(parts)>1 else ""
    return texto_completo, ""

def clean_float_for_qr(text):
    """Limpa o texto de um campo numérico para o QR Code"""
    if not text: return ""
    s = str(text).strip()
    s_no_thousands = s.replace('.', '')
    clean_s = s_no_thousands.replace(',', '.')
    
    try:
        val = float(clean_s)
        if val == int(val):
            return str(int(val))
        return str(val).rstrip('0').rstrip('.')
    except ValueError:
        return s.replace(',', '.')

def fetch_gramatura_by_artigo(artigo_nome_completo):
    try:
        conn = sqlite3.connect(DATABASE_NAME)
        cursor = conn.cursor()
        cursor.execute("SELECT Gramatura FROM gramaturas WHERE ArtigoCompleto = ?", (artigo_nome_completo,))
        result = cursor.fetchone()
        conn.close()
        if result: return str(result[0]).replace(',', '.')
    except Exception: pass
    
    try:
        base_url = "http://168.190.90.2:5000//consulta/gramaturaByArtigo"
        params = {"artigo_nome": artigo_nome_completo}
        response = requests.get(base_url, params=params, timeout=2)
        if response.status_code == 200:
            data = response.json()
            if isinstance(data, dict):
                gramatura = str(data.get("Gramatura", "0.00")).replace(',', '.')
                conn = sqlite3.connect(DATABASE_NAME)
                cursor = conn.cursor()
                cursor.execute("REPLACE INTO gramaturas (ArtigoCompleto, Gramatura, CdMae) VALUES (?, ?, ?)", 
                               (artigo_nome_completo, gramatura, data.get("CdMae")))
                conn.commit()
                conn.close()
                return gramatura
    except Exception: pass
    return "0.00"

def fetch_data_from_db(search_term=None, peso=None):
    data = None
    try:
        params = {}
        if peso is not None: params['peso'] = peso
        response = requests.get("http://168.190.90.2:5000//consulta/tinturariaDados", params=params, timeout=3)
        if response.status_code == 200:
            data = response.json()
            _save_ordens_data(data)
    except Exception: pass

    if not data:
        try:
            conn = sqlite3.connect(DATABASE_NAME)
            df_cache = pd.read_sql_query("SELECT NrOrdem, Qtd, SKU, DtPedido, Cliente, Maquina, PedidoEspecial, MetrosEstimados, Caixa, Peso FROM ordens ORDER BY NrOrdem DESC", conn)
            conn.close()
            data = df_cache.to_dict('records')
        except Exception: return None

    try:
        df = pd.DataFrame(data)
        rename_map = {"NrOrdem": "Ordem", "Qtd": "Quantity", "SKU": "ArtigoCompleto", "DtPedido": "DtOrdem", 
                      "Cliente": "Cliente", "Maquina": "Maquina", "PedidoEspecial": "PedidoEspecial", 
                      "MetrosEstimados": "Gramatura", "Caixa": "Caixa", "Peso": "Peso"}
        df.rename(columns=rename_map, inplace=True)
        
        if "ArtigoCompleto" in df.columns:
            df[['Artigo', 'Cor']] = df['ArtigoCompleto'].apply(lambda x: pd.Series(dividir_artigo_cor(str(x).upper())))
        else:
            df['Artigo'] = ""
            df['Cor'] = ""
        
        if "Quantity" in df.columns:
            df['Quantity_Raw'] = pd.to_numeric(df['Quantity'], errors='coerce')
            df['Quantity_Display'] = df['Quantity_Raw'].apply(
                lambda x: f"{int(x):,}".replace(",", ".") if pd.notna(x) and x == int(x) else f"{x:,.0f}".replace(",", ".") if pd.notna(x) else "0"
            )
            df['Quantity'] = df['Quantity_Raw'].apply(lambda x: f"{x:.4f}" if pd.notna(x) else "0.0000")
        else:
            df['Quantity_Display'] = "0"

        cols = ["Ordem", "Quantity_Display", "Artigo", "Cor", "DtOrdem", "Cliente", "Maquina", "PedidoEspecial", "Gramatura", "Caixa", "Peso", "Quantity"]
        for col in cols:
            if col not in df.columns: df[col] = ""
        df = df[cols]

        if "DtOrdem" in df.columns:
            df["DtOrdem"] = pd.to_datetime(df["DtOrdem"], errors="coerce", dayfirst=True).dt.strftime("%d/%m/%Y")
        
        if search_term:
            df = df[df['Ordem'].astype(str).str.contains(str(search_term), case=False, na=False)]
        
        return df
    except Exception: return None

def get_turno():
    hour = datetime.now(pytz.timezone("America/Sao_Paulo")).hour
    if 6 <= hour < 14: return "A"
    elif 14 <= hour < 22: return "B"
    else: return "C"

def fetch_operator_name(matricula):
    try:
        conn = sqlite3.connect(DATABASE_NAME)
        cursor = conn.cursor()
        cursor.execute("SELECT Operador FROM operadores WHERE Matricula = ?", (str(matricula).strip(),))
        result = cursor.fetchone()
        conn.close()
        if result: return result[0]
    except Exception: pass
    return "Operador não encontrado"

def remover_acentos(texto):
    if texto is None: return ""
    return unicodedata.normalize('NFKD', str(texto)).encode('ASCII', 'ignore').decode('ASCII')

def extract_float_from_text(text):
    if isinstance(text, (int, float)):
        return float(text)
    str_val = str(text).strip()
    match = re.search(r'(\d+[.,]?\d*)', str_val)
    if match:
        clean_val = match.group(1).replace(',', '.')
        try:
            return float(clean_val)
        except ValueError:
            return 0.0
    return 0.0

def calcular_metros(peso_str, gramatura_valor):
    try:
        peso_clean = extract_float_from_text(peso_str)
        gramatura_clean = extract_float_from_text(gramatura_valor)
        if peso_clean > 0 and gramatura_clean > 0:
            metros = int((peso_clean * 1000) / gramatura_clean)
            return f"{metros:,}".replace(",", ".")
    except Exception as e:
        print(f"Erro calculo metros: {e}")
    return "0"

class CaixaWorker(QThread):
    result_ready = Signal(str)
    def __init__(self, ordem, peso):
        super().__init__()
        self.ordem = ordem
        self.peso = peso
    def run(self):
        caixa = '0'
        try:
            url = "http://168.190.90.2:5000//consulta/tinturariaDados"
            params = {'ordem': self.ordem, 'peso': self.peso.replace(',', '.')}
            resp = requests.get(url, params=params, timeout=5)
            if resp.status_code == 200:
                data = resp.json()
                if data and len(data) > 0:
                    caixa = str(data[0].get('Caixa', '0')).strip()
        except: pass 
        self.result_ready.emit(caixa)

# --- JANELA DE DETALHES MELHORADA ---
class OrderDetailsDialog(QDialog):
    def __init__(self, parent=None, order_data=None, autocomplete_data=None):
        super().__init__(parent)
        self.setWindowTitle("Ficha de Artigo")
        if not order_data.get("Ordem"):
             self.setWindowTitle("Adicionar Ordem") 
        
        self.resize(800, 700) 
        self.data = order_data or {}
        self.autocomplete_data = autocomplete_data or []
        
        self.gramatura_val = str(self.data.get("Gramatura", "0.00"))
        if "Gramatura" in self.gramatura_val:
             self.gramatura_val = str(extract_float_from_text(self.gramatura_val))

        val_float = extract_float_from_text(self.gramatura_val)
        if val_float == 0.0 and self.data.get("Artigo"):
             artigo_completo = f"{self.data.get('Artigo', '')} {self.data.get('Cor', '')}".strip()
             recup = fetch_gramatura_by_artigo(artigo_completo)
             if recup != "0.00":
                 self.gramatura_val = recup
        
        self.is_new = not self.data.get("Ordem")
        self.caixa_worker = None
        
        self.mandatory_user_fields = [
            "MTF", "Tambores", "Operador", "Nº Cortes", 
            "Largura Acab", "Elasticidade Acab", PESO_LABEL
        ]
        
        self.setup_ui()
        self.setup_connections()
        self.initial_calculations()
        self.update_print_button_state() 

    def setup_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(12)
        main_layout.setContentsMargins(20, 20, 20, 20)
        
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        
        content_widget = QWidget()
        content_layout = QVBoxLayout(content_widget)
        content_layout.setSpacing(12)
        
        self.inputs = {}

        grp_produto = QGroupBox("Dados do Produto")
        layout_prod = QFormLayout(grp_produto)
        layout_prod.setLabelAlignment(Qt.AlignRight)
        layout_prod.setContentsMargins(15, 20, 15, 15)
        layout_prod.setVerticalSpacing(10)

        self.inputs["Ordem"] = QLineEdit(self.data.get("Ordem", ""))
        if not self.is_new: self.inputs["Ordem"].setReadOnly(True)
        self.inputs["Ordem"].setPlaceholderText("Ex: 123456")
        
        self.inputs["Artigo"] = QLineEdit(self.data.get("Artigo", ""))
        self.inputs["Artigo"].setPlaceholderText("Digite para buscar...")
        if not self.is_new: self.inputs["Artigo"].setReadOnly(True)
        else:
            completer = QCompleter([f"{a} ({c})" for a, c in self.autocomplete_data], self)
            completer.setFilterMode(Qt.MatchContains)
            completer.setCaseSensitivity(Qt.CaseInsensitive)
            self.inputs["Artigo"].setCompleter(completer)
            completer.activated.connect(self.on_autocomplete_selected) 

        self.inputs["Cor"] = QLineEdit(self.data.get("Cor", ""))
        self.inputs["Cor"].setReadOnly(True)

        self.inputs["Cliente"] = QLineEdit(self.data.get("Cliente", ""))
        if not self.is_new: self.inputs["Cliente"].setReadOnly(True)

        self.inputs["Volume Prog"] = QLineEdit(str(self.data.get("Quantity", "0")))
        self.inputs["Volume Prog"].setReadOnly(True)
        
        layout_prod.addRow("Nº Ordem:", self.inputs["Ordem"])
        layout_prod.addRow("Artigo:", self.inputs["Artigo"])
        layout_prod.addRow("Cor:", self.inputs["Cor"])
        layout_prod.addRow("Cliente:", self.inputs["Cliente"])
        layout_prod.addRow("Volume:", self.inputs["Volume Prog"])
        content_layout.addWidget(grp_produto)

        grp_prod = QGroupBox("Produção")
        grid_prod = QGridLayout(grp_prod)
        grid_prod.setContentsMargins(15, 20, 15, 15)
        grid_prod.setVerticalSpacing(10)
        grid_prod.setHorizontalSpacing(10)

        self.inputs["MTF"] = QLineEdit(self.data.get("Maquina", "")) 
        self.inputs["MTF"].setPlaceholderText("Ex: MTF-01")
        
        self.inputs["Tambores"] = QLineEdit()
        self.inputs["Tambores"].setPlaceholderText("Ex: 12")
        
        self.inputs["Turno"] = QLineEdit(get_turno())
        self.inputs["Turno"].setReadOnly(True)
        self.inputs["Turno"].setFixedWidth(60)
        
        self.inputs["Data Tingimento"] = QLineEdit(data_formatada)
        self.inputs["Data Tingimento"].setFixedWidth(110)

        self.inputs["Operador"] = QLineEdit() 
        self.inputs["Operador"].setFixedWidth(70)
        self.inputs["Operador"].setPlaceholderText("Mat.")
        
        self.inputs["Nome Operador"] = QLineEdit()
        self.inputs["Nome Operador"].setReadOnly(True)
        self.inputs["Nome Operador"].setPlaceholderText("Nome do Operador")

        self.inputs["Elasticidade Acab"] = QLineEdit()
        self.inputs["Elasticidade Acab"].setPlaceholderText("Ex: 10%")
        
        self.inputs["Largura Acab"] = QLineEdit()
        self.inputs["Largura Acab"].setPlaceholderText("Ex: 1.50m")
        
        self.inputs["Nº Cortes"] = QLineEdit()
        self.inputs["Nº Cortes"].setPlaceholderText("Ex: 2")

        grid_prod.addWidget(QLabel("MTF:"), 0, 0)
        grid_prod.addWidget(self.inputs["MTF"], 0, 1)
        grid_prod.addWidget(QLabel("Tambores:"), 0, 2)
        grid_prod.addWidget(self.inputs["Tambores"], 0, 3)

        grid_prod.addWidget(QLabel("Turno:"), 1, 0)
        grid_prod.addWidget(self.inputs["Turno"], 1, 1)
        grid_prod.addWidget(QLabel("Data:"), 1, 2)
        grid_prod.addWidget(self.inputs["Data Tingimento"], 1, 3)

        box_op = QHBoxLayout()
        box_op.setContentsMargins(0,0,0,0)
        box_op.setSpacing(8)
        box_op.addWidget(self.inputs["Operador"])
        box_op.addWidget(self.inputs["Nome Operador"])
        grid_prod.addWidget(QLabel("Operador:"), 2, 0)
        grid_prod.addLayout(box_op, 2, 1, 1, 3)

        grid_prod.addWidget(QLabel("Nº Cortes:"), 3, 0)
        grid_prod.addWidget(self.inputs["Nº Cortes"], 3, 1)
        grid_prod.addWidget(QLabel("Largura:"), 3, 2)
        grid_prod.addWidget(self.inputs["Largura Acab"], 3, 3)
        
        grid_prod.addWidget(QLabel("Elasticidade:"), 4, 0)
        grid_prod.addWidget(self.inputs["Elasticidade Acab"], 4, 1)
        content_layout.addWidget(grp_prod)

        grp_medidas = QGroupBox("Cálculos e Medidas")
        layout_calc = QGridLayout(grp_medidas)
        layout_calc.setContentsMargins(15, 20, 15, 15)
        layout_calc.setVerticalSpacing(12)
        layout_calc.setHorizontalSpacing(10)

        initial_caixa_value = str(self.data.get("Caixa", "")).strip()
        if not initial_caixa_value or initial_caixa_value == '0':
            initial_caixa_value = "Sem Padrão de Caixa"
            
        self.inputs["Caixa"] = QLineEdit(initial_caixa_value)
        self.inputs["Caixa"].setReadOnly(True)

        self.inputs[PESO_LABEL] = QLineEdit(self.data.get("Peso", "") if not self.is_new else "0.000")
        self.inputs[PESO_LABEL].setStyleSheet("""
            font-weight: bold; 
            font-size: 18px; 
            color: #A31D1D; 
            border: 2px solid #A31D1D;
            background-color: #FEF2F2;
        """)
        self.inputs[PESO_LABEL].setAlignment(Qt.AlignCenter)
        self.inputs[PESO_LABEL].setPlaceholderText("Ex: 150.500")

        self.inputs["Metros"] = QLineEdit()
        self.inputs["Metros"].setReadOnly(True)
        self.inputs["Metros"].setStyleSheet("font-weight: bold; font-size: 16px; background-color: #F3F4F6; color: #1F2937;")
        self.inputs["Metros"].setPlaceholderText("Calculado...")
        
        self.inputs["Observações"] = QLineEdit()
        self.inputs["Observações"].setPlaceholderText("Observações adicionais...")
        
        self.inputs["Quant. Cópias"] = QLineEdit("1")
        self.inputs["Quant. Cópias"].setFixedWidth(60)

        layout_calc.addWidget(QLabel("PESO (KG):"), 0, 0)
        layout_calc.addWidget(self.inputs[PESO_LABEL], 0, 1)
        layout_calc.addWidget(QLabel("Caixa:"), 0, 2)
        layout_calc.addWidget(self.inputs["Caixa"], 0, 3)
        layout_calc.addWidget(QLabel("Metros:"), 1, 0)
        layout_calc.addWidget(self.inputs["Metros"], 1, 1)
        layout_calc.addWidget(QLabel("Quant. Cópias:"), 1, 2)
        layout_calc.addWidget(self.inputs["Quant. Cópias"], 1, 3)
        layout_calc.addWidget(QLabel("Observações:"), 2, 0)
        layout_calc.addWidget(self.inputs["Observações"], 2, 1, 1, 3)
        content_layout.addWidget(grp_medidas)
        
        scroll.setWidget(content_widget)
        main_layout.addWidget(scroll)

        self.btn_print = QPushButton("IMPRIMIR FICHA")
        self.btn_print.setCursor(Qt.PointingHandCursor)
        self.btn_print.setMinimumHeight(50)
        self.btn_print.clicked.connect(self.print_order_logic)
        self.btn_print.setEnabled(False) 
        main_layout.addWidget(self.btn_print)

    def setup_connections(self):
        self.inputs["Data Tingimento"].textEdited.connect(self.mask_date)
        self.inputs["Operador"].editingFinished.connect(self.fetch_operator)
        self.inputs["Operador"].textEdited.connect(self.update_print_button_state)
        self.inputs[PESO_LABEL].textEdited.connect(self.format_decimal_input)
        self.inputs[PESO_LABEL].textEdited.connect(self.update_calculations)
        self.inputs[PESO_LABEL].textEdited.connect(self.update_print_button_state)
        self.inputs[PESO_LABEL].editingFinished.connect(self.format_peso_output)
        for key in self.mandatory_user_fields:
            if key not in ["Operador", PESO_LABEL]: 
                self.inputs[key].textEdited.connect(self.update_print_button_state)
        if self.is_new:
            self.inputs["Ordem"].textEdited.connect(self.update_print_button_state)
        self.inputs["Observações"].textEdited.connect(lambda: None) 
        self.inputs["Caixa"].textEdited.connect(self.update_print_button_state)

    def is_all_mandatory_fields_filled(self):
        required_data_fields = ["Ordem", "Artigo", "Cor", "Cliente", "Volume Prog", "Metros"]
        for key in required_data_fields:
            if not self.inputs.get(key): return False
            val = self.inputs[key].text().strip()
            if not val or val == "Sem Padrão de Caixa":
                 return False
            if key in ["Volume Prog", "Metros"]:
                 val_numeric = val.replace('.', '').replace(',', '.')
                 try:
                    if float(val_numeric) <= 0: return False
                 except: return False
        for key in self.mandatory_user_fields:
            if not self.inputs.get(key): return False
            val = self.inputs[key].text().strip()
            if not val: return False
            if key == PESO_LABEL:
                peso_val = val.replace(',', '.')
                try:
                    if float(peso_val) <= 0: return False
                except: return False
        return True

    @Slot()
    @Slot(str) 
    def update_print_button_state(self):
        is_filled = self.is_all_mandatory_fields_filled()
        self.btn_print.setEnabled(is_filled)

    def mask_date(self, text):
        text = re.sub(r'\D', '', text)
        if len(text) > 2: text = f"{text[:2]}/{text[2:]}"
        if len(text) > 5: text = f"{text[:5]}/{text[5:]}"
        self.inputs["Data Tingimento"].setText(text[:10])

    def fetch_operator(self):
        mat = self.inputs["Operador"].text().strip()
        if mat:
            nome = fetch_operator_name(mat)
            self.inputs["Nome Operador"].setText(nome)
            self.inputs["Operador"].setReadOnly(True)
            self.inputs["Operador"].setStyleSheet("""
                background-color: #E5E7EB; 
                color: #374151;
                border: 1px solid #D1D5DB;
            """)

    def on_autocomplete_selected(self, text):
        match = re.search(r'(.+)\s+\((.+)\)\s*', text)
        if match:
            artigo = match.group(1).strip()
            cor = match.group(2).strip()
        else:
            artigo = text
            cor = ""
        self.inputs["Artigo"].setText(artigo)
        self.inputs["Cor"].setText(cor)
        artigo_completo = f"{artigo} {cor}" if cor else artigo
        self.gramatura_val = fetch_gramatura_by_artigo(artigo_completo)
        self.update_calculations()
        self.update_print_button_state()

    def format_decimal_input(self, text):
        limpo = "".join([c for c in text.replace(",", ".") if c.isdigit() or c == '.'])
        parts = limpo.split('.')
        if len(parts) > 2: limpo = parts[0] + '.' + "".join(parts[1:])
        if '.' in limpo:
            p = limpo.split('.')
            if len(p[1]) > 3: limpo = f"{p[0]}.{p[1][:3]}"
        if self.inputs[PESO_LABEL].text() != limpo:
            self.inputs[PESO_LABEL].setText(limpo)

    def format_peso_output(self):
        try:
            val = float(self.inputs[PESO_LABEL].text().replace(',', '.'))
            self.inputs[PESO_LABEL].setText(f"{val:.3f}")
        except:
            self.inputs[PESO_LABEL].setText("0.000")

    def update_calculations(self):
        peso = self.inputs[PESO_LABEL].text()
        metros = calcular_metros(peso, self.gramatura_val)
        self.inputs["Metros"].setText(metros)
        ordem = self.inputs["Ordem"].text()
        if self.data.get("Ordem") and peso.strip():
            if self.caixa_worker and self.caixa_worker.isRunning():
                self.caixa_worker.terminate() 
            self.caixa_worker = CaixaWorker(ordem, peso)
            self.caixa_worker.result_ready.connect(self.update_caixa_ui)
            self.caixa_worker.start()
        self.update_print_button_state() 

    @Slot(str)
    def update_caixa_ui(self, caixa):
        caixa_limpa = str(caixa).strip()
        if not caixa_limpa or caixa_limpa == '0':
            self.inputs["Caixa"].setText("Sem Padrão de Caixa")
        else:
            self.inputs["Caixa"].setText(caixa)
        self.update_print_button_state()

    def initial_calculations(self):
        if self.data.get("Metros"):
             val = str(self.data.get("Metros"))
             clean = extract_float_from_text(val)
             if clean > 0:
                self.inputs["Metros"].setText(f"{int(clean):,}".replace(",", "."))
             else:
                self.update_calculations()
        else:
             self.update_calculations()

    def print_order_logic(self):
        if not self.is_all_mandatory_fields_filled():
            QMessageBox.warning(self, "Atenção", "Preencha todos os campos obrigatórios antes de imprimir.")
            return
        order_data = {}
        mapping = {
            "Ordem": "Ordem", "Artigo": "Artigo", "Cor": "Cor", "Volume Prog": "Volume Prog",
            "Cliente": "Cliente", "Caixa": "Caixa",
            "MTF": "MTF", "Turno": "Turno", "Data Tingimento": "Data Tingimento",
            PESO_LABEL: PESO_LABEL, "Metros": "Metros",
            "Observações": "Observações", "Tambores": "Tambores", "Nº Cortes": "Nº Cortes",
            "Elasticidade Acab": "Elasticidade Acab", "Largura Acab": "Largura Acab",
            "Distribuição": "Distribuição"
        }
        for label_ui, key_ui in self.inputs.items():
            if label_ui in mapping:
                order_data[label_ui] = key_ui.text()
        
        order_data["Gramatura"] = str(extract_float_from_text(self.gramatura_val))
        order_data["Operador"] = self.inputs["Nome Operador"].text() if self.inputs["Nome Operador"].text() else self.inputs["Operador"].text()
        order_data["Quantity"] = order_data.get("Volume Prog")
        
        try:
            printer_name = r'ELGIN i8'
            printer_handle = win32print.OpenPrinter(printer_name)
            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(printer_name)
            
            pedido_especial = self.data.get("PedidoEspecial", "NÃO")
            titulo = "Ficha de Artigo         *** PedidoEspecial ***" if str(pedido_especial).upper() == 'SIM' else "Ficha do Artigo"

            hdc.StartDoc(titulo)
            hdc.StartPage()
            hdc.TextOut(10, 10, titulo)

            pos_x, pos_y = 30, 50
            w_name, w_val, h_cell = 250, 290, 50
            
            print_order_list = ["Ordem", "Artigo", "Cor", "Volume Prog", "Data Tingimento", 
                                "Elasticidade Acab", "Largura Acab", "Cliente", "MTF", 
                                "Nº Cortes", "Distribuição", "Operador", "Turno", "Tambores", "Caixa", 
                                PESO_LABEL, "Metros", "Observações"]

            for label in print_order_list:
                val = order_data.get(label, "")
                hdc.MoveTo(pos_x, pos_y); hdc.LineTo(pos_x + w_name, pos_y); hdc.LineTo(pos_x + w_name, pos_y + h_cell); hdc.LineTo(pos_x, pos_y + h_cell); hdc.LineTo(pos_x, pos_y)
                hdc.MoveTo(pos_x + w_name, pos_y); hdc.LineTo(pos_x + w_name + w_val, pos_y); hdc.LineTo(pos_x + w_name + w_val, pos_y + h_cell); hdc.LineTo(pos_x + w_name, pos_y)
                hdc.TextOut(pos_x + 10, pos_y + 15, label)
                hdc.TextOut(pos_x + w_name + 10, pos_y + 15, str(val)[0:35])
                pos_y += h_cell

            qr_data = {
                "Ordem": remover_acentos(order_data.get("Ordem")),
                "VolumeProg": clean_float_for_qr(order_data.get("Quantity") or order_data.get("Volume Prog")),
                "Artigo": remover_acentos(order_data.get("Artigo")),
                "Cor": remover_acentos(order_data.get("Cor")),
                "Tambores": clean_float_for_qr(order_data.get(TAMBORES_LABEL)),
                "Caixa": remover_acentos(order_data.get("Caixa")) if order_data.get("Caixa") != "Sem Padrão de Caixa" else "SP",
                "Peso": clean_float_for_qr(order_data.get(PESO_LABEL)),
                "Metros": clean_float_for_qr(order_data.get("Metros")), 
                "DataTingimento": order_data.get("Data Tingimento", ""),
                "NumCorte": order_data.get("Nº Cortes", ""),
            }
            
            img_qr = qrcode.make(json.dumps(qr_data))
            path_qr = "temp_qr.png"
            img_qr.save(path_qr)
            
            img_pil = Image.open(path_qr)
            qr_sz = 350 
            img_resized = img_pil.resize((qr_sz, qr_sz), Image.NEAREST)
            dib = ImageWin.Dib(img_resized)
            
            qr_x = 100 
            qr_y = pos_y + 20
            dib.draw(hdc.GetHandleOutput(), (qr_x, qr_y, qr_x + qr_sz, qr_y + qr_sz))

            hdc.EndPage()
            hdc.EndDoc()
            hdc.DeleteDC()
            win32print.ClosePrinter(printer_handle)
            QMessageBox.information(self, "Sucesso", "Ficha enviada para impressora!")
        except Exception as e:
            QMessageBox.critical(self, "Erro de Impressão", f"Não foi possível imprimir:\n{str(e)}")

# --- JANELA PRINCIPAL MELHORADA ---
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Sistema de Programação - Ordem de Produção")
        self.resize(1400, 850)
        if os.path.exists("C:/FichaArtigo/icon_form.ico"):
            self.setWindowIcon(QIcon("C:/FichaArtigo/icon_form.ico"))

        self.autocomplete_data = []
        self.current_theme = 'light' 
        
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(25, 25, 25, 25)
        main_layout.setSpacing(15)

        self.tabs = QTabWidget()
        main_layout.addWidget(self.tabs)

        self.setup_tab_tingimento()
        self.setup_tab_retingimento()
        
        footer_layout = QHBoxLayout()
        lbl_ver = QLabel(f"v{APP_VERSION}")
        lbl_ver.setStyleSheet("color: #9CA3AF; font-weight: 600; font-size: 11px;")
        footer_layout.addStretch()
        footer_layout.addWidget(lbl_ver)
        main_layout.addLayout(footer_layout)
        
        QTimer.singleShot(100, self.refresh_data)

    def toggle_theme(self):
        if self.current_theme == 'light':
            QApplication.instance().setStyleSheet(DARK_STYLESHEET)
            self.current_theme = 'dark'
            self.btn_toggle_theme.setText("Tema Claro")
        else:
            QApplication.instance().setStyleSheet(LIGHT_STYLESHEET)
            self.current_theme = 'light'
            self.btn_toggle_theme.setText("Tema Escuro")

    def setup_tab_tingimento(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        toolbar = QHBoxLayout()
        toolbar.setSpacing(10)
        
        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("Pesquisar por Nº Ordem...")
        self.txt_search.setFixedWidth(380)
        self.txt_search.setStyleSheet("font-size: 14px;")
        self.txt_search.returnPressed.connect(self.search_data)
        
        btn_search = QPushButton("Pesquisar")
        btn_search.clicked.connect(self.search_data)
        btn_search.setFixedWidth(140)
        
        btn_refresh = QPushButton("Atualizar")
        btn_refresh.clicked.connect(self.refresh_data)
        btn_refresh.setFixedWidth(130)
        btn_refresh.setStyleSheet("""
            QPushButton {
                background-color: #00897B; 
                color: white;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #00796B;
            }
            QPushButton:pressed {
                background-color: #004D40;
            }
        """)
        
        self.btn_toggle_theme = QPushButton("Tema Escuro")
        self.btn_toggle_theme.clicked.connect(self.toggle_theme)
        self.btn_toggle_theme.setFixedWidth(150)
        self.btn_toggle_theme.setStyleSheet("""
            QPushButton {
                background-color: #3B82F6;
            }
            QPushButton:hover {
                background-color: #2563EB;
            }
        """)
        
        btn_add = QPushButton("Nova Ordem")
        btn_add.clicked.connect(self.add_new_order)
        btn_add.setFixedWidth(150)
        btn_add.setStyleSheet("""
            QPushButton {
                background-color: #059669;
            }
            QPushButton:hover {
                background-color: #047857;
            }
        """)
        
        toolbar.addWidget(self.txt_search)
        toolbar.addWidget(btn_search)
        toolbar.addWidget(btn_refresh)
        toolbar.addStretch()
        toolbar.addWidget(self.btn_toggle_theme)
        toolbar.addWidget(btn_add)
        layout.addLayout(toolbar)
        
        self.table = QTableWidget()
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.verticalHeader().setVisible(False) 
        self.table.verticalHeader().setDefaultSectionSize(50)
        
        headers = ["Ordem", "Volume", "Artigo", "Cor", "Data Pedido", "Cliente"]
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        
        header_view = self.table.horizontalHeader()
        header_view.setSectionResizeMode(QHeaderView.Stretch)
        header_view.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header_view.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        
        self.table.doubleClicked.connect(self.on_table_double_click)
        layout.addWidget(self.table)
        self.tabs.addTab(tab, "TINGIMENTO")

    def setup_tab_retingimento(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setAlignment(Qt.AlignTop)
        layout.setContentsMargins(60, 40, 60, 40)
        
        grp = QGroupBox("Ficha de Reprocesso")
        grp.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        form = QFormLayout(grp)
        form.setSpacing(15)
        form.setLabelAlignment(Qt.AlignRight)
        form.setContentsMargins(20, 25, 20, 20)
        
        self.re_inputs = {}
        fields = ["Quant. kg", "Defeito", "Data", "Vistoria", "Ordem"]
        placeholders = {
            "Quant. kg": "Ex: 50.0", 
            "Defeito": "Ex: Mancha de tinta", 
            "Vistoria": "Ex: João Silva", 
            "Ordem": "Ex: 123456"
        }
        
        for f in fields:
            inp = QLineEdit()
            inp.setMinimumHeight(40)
            if f in placeholders:
                inp.setPlaceholderText(placeholders[f])
            self.re_inputs[f] = inp
            
            label = QLabel(f"{f}:")
            label.setStyleSheet("font-weight: 600;")
            form.addRow(label, inp)
            
        self.re_inputs["Data"].setText(datetime.now().strftime("%d/%m/%Y"))
        self.re_inputs["Data"].textEdited.connect(lambda t: self.mask_date_generic(t, self.re_inputs["Data"]))
        
        btn_print_re = QPushButton("IMPRIMIR REPROCESSO")
        btn_print_re.setCursor(Qt.PointingHandCursor)
        btn_print_re.setMinimumHeight(55)
        btn_print_re.clicked.connect(self.print_reprocesso)
        
        layout.addWidget(grp)
        layout.addSpacing(25)
        layout.addWidget(btn_print_re)
        self.tabs.addTab(tab, "REPROCESSO")

    def mask_date_generic(self, text, widget):
        text = re.sub(r'\D', '', text)
        if len(text) > 2: text = f"{text[:2]}/{text[2:]}"
        if len(text) > 5: text = f"{text[:5]}/{text[5:]}"
        widget.setText(text[:10])

    def refresh_data(self):
        df = fetch_data_from_db()
        self.populate_table(df)
        self.load_autocomplete(df)

    def search_data(self):
        term = self.txt_search.text().strip()
        df = fetch_data_from_db(search_term=term if term else None)
        self.populate_table(df)

    def populate_table(self, df):
        self.table.setRowCount(0)
        if df is None or df.empty: return
        self.table.setRowCount(len(df))
        cols_map = ["Ordem", "Quantity_Display", "Artigo", "Cor", "DtOrdem", "Cliente"]
        font_item = QFont()
        font_item.setPointSize(12)
        
        for row_idx, row in df.iterrows():
            for col_idx, col_name in enumerate(cols_map):
                val = str(row.get(col_name, ""))
                item = QTableWidgetItem(val)
                item.setFont(font_item)
                item.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(row_idx, col_idx, item)
            
            hidden_data = {
                "Maquina": row.get("Maquina"),
                "PedidoEspecial": row.get("PedidoEspecial"),
                "Gramatura": row.get("Gramatura"),
                "Caixa": row.get("Caixa"),
                "Peso": row.get("Peso"),
                "Quantity": row.get("Quantity"),
                "Metros": calcular_metros(row.get("Peso"), row.get("Gramatura")) 
            }
            self.table.item(row_idx, 0).setData(Qt.UserRole, hidden_data)

    def load_autocomplete(self, df):
        if df is None or "Artigo" not in df.columns: return
        artigos = []
        for _, row in df.iterrows():
            base = str(row.get('Artigo', '')).strip()
            cor = str(row.get('Cor', '')).strip()
            if base and base != 'NAN': artigos.append((base, cor))
        self.autocomplete_data = sorted(list(set(artigos)))

    def add_new_order(self):
        dlg = OrderDetailsDialog(self, order_data={}, autocomplete_data=self.autocomplete_data)
        dlg.exec()

    def on_table_double_click(self, index):
        row = index.row()
        ordem = self.table.item(row, 0).text()
        qtd_display = self.table.item(row, 1).text()
        artigo = self.table.item(row, 2).text()
        cor = self.table.item(row, 3).text()
        dt = self.table.item(row, 4).text()
        cli = self.table.item(row, 5).text()
        hidden = self.table.item(row, 0).data(Qt.UserRole)
        order_data = {
            "Ordem": ordem, "Quantity": qtd_display, "Artigo": artigo, "Cor": cor,
            "DtOrdem": dt, "Cliente": cli, 
            "Maquina": hidden.get("Maquina"), 
            "PedidoEspecial": hidden.get("PedidoEspecial"),
            "Gramatura": str(hidden.get("Gramatura")),
            "Caixa": hidden.get("Caixa"),
            "Peso": str(hidden.get("Peso")),
            "Metros": hidden.get("Metros")
        }
        dlg = OrderDetailsDialog(self, order_data=order_data, autocomplete_data=self.autocomplete_data)
        dlg.exec()

    def print_reprocesso(self):
        data = {k: v.text() for k, v in self.re_inputs.items()}
        if not data.get("Ordem") or not data.get("Quant. kg"):
            QMessageBox.warning(self, "Atenção", "Preencha pelo menos Ordem e Quantidade!")
            return
        try:
            p_name = r'ELGIN i8'
            h = win32print.OpenPrinter(p_name)
            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(p_name)
            hdc.StartDoc("Reprocesso")
            hdc.StartPage()
            x, y = 30, 100
            hdc.TextOut(x, y, "=== REPROCESSO ==="); y+=50
            hdc.TextOut(x, y, "Ficha de Artigo"); y+=50
            for k, v in data.items():
                hdc.TextOut(x, y, f"{k}: {v}")
                y += 55
            hdc.EndPage(); hdc.EndDoc(); hdc.DeleteDC()
            win32print.ClosePrinter(h)
            for inp in self.re_inputs.values(): 
                inp.clear()
            self.re_inputs["Data"].setText(datetime.now().strftime("%d/%m/%Y"))
            QMessageBox.information(self, "Sucesso", "Reprocesso enviado para impressora!")
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Não foi possível imprimir:\n{str(e)}")

if __name__ == "__main__":
    # --- CORREÇÃO DE DPI E SERRILHADO ---
    os.environ["QT_AUTO_SCREEN_SCALE_FACTOR"] = "1"
    if hasattr(Qt, 'AA_EnableHighDpiScaling'):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, 'AA_UseHighDpiPixmaps'):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)

    init_db()
    
    t1 = threading.Thread(target=run_periodic_ordens_update, daemon=True)
    t1.start()
    t2 = threading.Thread(target=run_periodic_operadores_update, daemon=True)
    t2.start()
    
    app = QApplication(sys.argv)
    
    # --- CONFIGURAÇÃO DE FONTE SUAVIZADA ---
    font = QFont("Segoe UI", 10) 
    font.setStyleStrategy(QFont.PreferAntialias)
    app.setFont(font)
    
    app.setStyleSheet(LIGHT_STYLESHEET) 
    
    window = MainWindow()
    window.show()
    sys.exit(app.exec())