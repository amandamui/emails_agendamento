import contextlib
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

with patch.dict(os.environ, {"BRA_EMAIL": "teste@example.invalid", "BRA_SENHA": "senha-de-teste"}):
    import extrator


class LocalizadorSimulado:
    def __init__(self, visivel: bool = True):
        self.visivel = visivel

    @property
    def first(self):
        return self

    def click(self, **kwargs):
        pass

    def locator(self, seletor: str):
        return self

    def wait_for(self, **kwargs):
        pass

    def or_(self, outro):
        return self

    def is_visible(self):
        return self.visivel


class TesteExtrator(unittest.TestCase):
    def test_erro_na_captura_nao_interrompe_filiais_nem_marcador(self):
        with tempfile.TemporaryDirectory() as temporario:
            pasta = Path(temporario)
            pasta_downloads = pasta / "downloads"
            pasta_erros = pasta / "erros"
            pasta_downloads.mkdir()
            pasta_erros.mkdir()
            marcador = pasta / "_extracao_concluida.txt"

            pagina = MagicMock()
            pagina.locator.side_effect = lambda seletor: (
                LocalizadorSimulado(visivel=False)
                if seletor == 'button[data-bs-original-title="Exportar para o Excel"]'
                else LocalizadorSimulado(visivel=True)
            )
            pagina.screenshot.side_effect = [OSError("falha simulada"), None]

            navegador = MagicMock()
            navegador.new_context.return_value.new_page.return_value = pagina
            contexto_playwright = MagicMock()
            contexto_playwright.__enter__.return_value.chromium.launch.return_value = navegador

            with (
                patch.object(extrator, "sync_playwright", return_value=contexto_playwright),
                patch.object(extrator, "acessar_portal_e_logar"),
                patch.object(extrator, "FILIAIS", ["Filial Com Erro", "Filial Seguinte"]),
                patch.object(extrator, "PASTA_DOWNLOADS", pasta_downloads),
                patch.object(extrator, "PASTA_ERROS", pasta_erros),
                patch.object(extrator, "MARCADOR_EXTRACAO", marcador),
                contextlib.redirect_stdout(io.StringIO()) as console,
            ):
                extrator.baixar_planilhas()

            self.assertEqual(pagina.screenshot.call_count, 2)
            self.assertEqual(
                pagina.screenshot.call_args_list[1].kwargs["path"],
                str(pasta_erros / "Filial Seguinte.png"),
            )
            self.assertIn("⚠️", console.getvalue())
            self.assertIn("Filial Com Erro", console.getvalue())
            self.assertIn(str(pasta_erros / "Filial Com Erro.png"), console.getvalue())
            self.assertIn("falha simulada", console.getvalue())
            self.assertIn("0 baixadas | 2 sem registros | 0 com erro", marcador.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
