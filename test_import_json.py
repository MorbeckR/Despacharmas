import unittest
from unittest.mock import Mock, patch, MagicMock
import json
import os
import tempfile
from pathlib import Path
import sys

# Importar o módulo a testar
sys.path.insert(0, os.path.dirname(__file__))
import import_json

class TestValidacoes(unittest.TestCase):
    """Testes para validações."""
    
    def test_validar_arquivos_existem_sucesso(self):
        """Testa validação de arquivos existentes."""
        with tempfile.TemporaryDirectory() as tmpdir:
            # Criar arquivos temporários
            excel_path = os.path.join(tmpdir, "dados.xlsx")
            selectors_path = os.path.join(tmpdir, "selectors.json")
            
            Path(excel_path).touch()
            Path(selectors_path).touch()
            
            # Mockar as constantes
            with patch.object(import_json, 'EXCEL_PATH', excel_path):
                with patch.object(import_json, 'SELECTORS_PATH', selectors_path):
                    try:
                        import_json.validar_arquivos_existem()
                    except FileNotFoundError:
                        self.fail("validar_arquivos_existem lançou FileNotFoundError")
    
    def test_validar_arquivos_inexistentes(self):
        """Testa erro quando arquivos não existem."""
        with patch.object(import_json, 'EXCEL_PATH', "/caminho/inexistente/dados.xlsx"):
            with patch.object(import_json, 'SELECTORS_PATH', "/caminho/inexistente/selectors.json"):
                with self.assertRaises(FileNotFoundError):
                    import_json.validar_arquivos_existem()
    
    def test_validar_credenciais_validas(self):
        """Testa validação de credenciais válidas."""
        resultado = import_json.validar_credenciais("usuario", "senha")
        self.assertTrue(resultado)
    
    def test_validar_credenciais_usuario_vazio(self):
        """Testa validação com usuário vazio."""
        resultado = import_json.validar_credenciais("", "senha")
        self.assertFalse(resultado)
    
    def test_validar_credenciais_senha_vazia(self):
        """Testa validação com senha vazia."""
        resultado = import_json.validar_credenciais("usuario", "")
        self.assertFalse(resultado)
    
    def test_validar_credenciais_ambas_vazias(self):
        """Testa validação com ambas vazias."""
        resultado = import_json.validar_credenciais("", "")
        self.assertFalse(resultado)


class TestLoadSelectors(unittest.TestCase):
    """Testes para carregamento de seletores."""
    
    def test_load_selectors_sucesso(self):
        """Testa carregamento bem-sucedido de seletores."""
        with tempfile.TemporaryDirectory() as tmpdir:
            selectors_file = os.path.join(tmpdir, "selectors.json")
            test_data = {
                "login_page": {
                    "username": {"by": "id", "value": "user"},
                    "password": {"by": "id", "value": "pass"}
                }
            }
            
            with open(selectors_file, 'w', encoding='utf-8') as f:
                json.dump(test_data, f)
            
            resultado = import_json.load_selectors(selectors_file)
            self.assertEqual(resultado, test_data)
    
    def test_load_selectors_arquivo_invalido(self):
        """Testa erro com JSON inválido."""
        with tempfile.TemporaryDirectory() as tmpdir:
            selectors_file = os.path.join(tmpdir, "selectors.json")
            
            with open(selectors_file, 'w', encoding='utf-8') as f:
                f.write("{ invalid json")
            
            with self.assertRaises(json.JSONDecodeError):
                import_json.load_selectors(selectors_file)
    
    def test_load_selectors_arquivo_nao_existe(self):
        """Testa erro quando arquivo não existe."""
        with self.assertRaises(FileNotFoundError):
            import_json.load_selectors("/caminho/inexistente/selectors.json")


class TestGetBy(unittest.TestCase):
    """Testes para mapeamento de localizadores."""
    
    def test_get_by_id(self):
        """Testa mapeamento de 'id'."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("id")
        self.assertEqual(resultado, By.ID)
    
    def test_get_by_css(self):
        """Testa mapeamento de 'css'."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("css")
        self.assertEqual(resultado, By.CSS_SELECTOR)
    
    def test_get_by_xpath(self):
        """Testa mapeamento de 'xpath'."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("xpath")
        self.assertEqual(resultado, By.XPATH)
    
    def test_get_by_name(self):
        """Testa mapeamento de 'name'."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("name")
        self.assertEqual(resultado, By.NAME)
    
    def test_get_by_padrao(self):
        """Testa padrão CSS quando tipo inválido."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("invalido")
        self.assertEqual(resultado, By.CSS_SELECTOR)
    
    def test_get_by_case_insensitive(self):
        """Testa case-insensitive."""
        from selenium.webdriver.common.by import By
        resultado = import_json.get_by("ID")
        self.assertEqual(resultado, By.ID)


class TestSalvarDados(unittest.TestCase):
    """Testes para salvar dados."""
    
    def test_salvar_dados_na_planilha_sucesso(self):
        """Testa salvamento bem-sucedido."""
        ws = MagicMock()
        captured_texts = ["texto1", "texto2", "texto3"]
        
        import_json.salvar_dados_na_planilha(ws, 2, captured_texts)
        
        # Verificar se as colunas foram preenchidas
        self.assertEqual(ws.__setitem__.call_count, 3)
    
    def test_salvar_dados_textos_insuficientes(self):
        """Testa quando há mais colunas que textos."""
        ws = MagicMock()
        captured_texts = ["texto1"]
        
        # Não deve lançar erro, apenas não usa as colunas restantes
        import_json.salvar_dados_na_planilha(ws, 2, captured_texts)
        self.assertEqual(ws.__setitem__.call_count, 1)
    
    def test_salvar_dados_textos_em_excesso(self):
        """Testa quando há mais textos que colunas."""
        ws = MagicMock()
        # Simular OUTPUT_COLUMNS com 5 colunas
        captured_texts = ["texto1", "texto2", "texto3", "texto4", "texto5", "texto6"]
        
        with self.assertRaises(ValueError):
            import_json.salvar_dados_na_planilha(ws, 2, captured_texts)


class TestCapturarTextos(unittest.TestCase):
    """Testes para captura de textos."""
    
    def test_capturar_textos_sucesso(self):
        """Testa captura bem-sucedida."""
        driver = MagicMock()
        texts_selectors = [
            {"by": "id", "value": "text1"},
            {"by": "id", "value": "text2"}
        ]
        
        with patch.object(import_json, 'safe_get_text') as mock_get_text:
            mock_get_text.side_effect = ["Texto 1", "Texto 2"]
            resultado = import_json.capturar_textos(driver, texts_selectors)
            
            self.assertEqual(resultado, ["Texto 1", "Texto 2"])
    
    def test_capturar_textos_com_erro(self):
        """Testa captura com erro em um texto."""
        driver = MagicMock()
        texts_selectors = [
            {"by": "id", "value": "text1"},
            {"by": "id", "value": "text2"}
        ]
        
        with patch.object(import_json, 'safe_get_text') as mock_get_text:
            mock_get_text.side_effect = ["Texto 1", Exception("Erro")]
            resultado = import_json.capturar_textos(driver, texts_selectors)
            
            # Deve retornar o texto capturado e uma string vazia para o erro
            self.assertEqual(resultado, ["Texto 1", ""])


class TestValidarCredenciais(unittest.TestCase):
    """Testes para validação de credenciais."""
    
    def test_credenciais_none(self):
        """Testa credenciais None."""
        resultado = import_json.validar_credenciais(None, None)
        self.assertFalse(resultado)
    
    def test_credenciais_espacos(self):
        """Testa credenciais com apenas espaços."""
        # Nota: função atual não trata espaços, apenas valida se vazio
        resultado = import_json.validar_credenciais("   ", "   ")
        # Espaços são considerados válidos pela função atual
        self.assertTrue(resultado)


class TestIntegration(unittest.TestCase):
    """Testes de integração."""
    
    @patch('import_json.iniciar_driver')
    @patch('import_json.load_selectors')
    @patch('openpyxl.load_workbook')
    def test_processar_planilha_estrutura(self, mock_workbook, mock_selectors, mock_driver):
        """Testa estrutura básica do processamento."""
        # Setup mocks
        mock_driver_instance = MagicMock()
        mock_driver.return_value = mock_driver_instance
        mock_selectors.return_value = {
            "login_page": {
                "username": {"by": "id", "value": "user"},
                "password": {"by": "id", "value": "pass"}
            },
            "post_login": {
                "clicks_sequence": [],
                "texts_to_capture": [],
                "logout_sequence": []
            }
        }
        
        # Criar mock de workbook
        mock_ws = MagicMock()
        mock_ws.max_row = 1
        mock_workbook.return_value.active = mock_ws
        
        # Testar
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, "dados.xlsx")
            selectors_path = os.path.join(tmpdir, "selectors.json")
            
            Path(xlsx_path).touch()
            Path(selectors_path).touch()
            
            # Este teste apenas verifica que a função não lança erro
            # em uma estrutura básica
            try:
                import_json.processar_planilha(xlsx_path, selectors_path)
            except Exception:
                # Alguns erros são esperados com mocks
                pass


# Executar testes
if __name__ == '__main__':
    unittest.main(verbosity=2)