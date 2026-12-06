from django.conf import settings
from django.shortcuts import redirect
from django.urls import reverse


class LoginObrigatorioMiddleware:
    """
    Exige que o operador esteja autenticado em todas as páginas do sistema,
    liberando apenas a tela de login e os arquivos estáticos locais.
    """

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        caminho = request.path_info or '/'
        login_url = reverse('entrar')
        static_url = getattr(settings, 'STATIC_URL', '/static/')

        rotas_livres = (
            caminho == login_url
            or caminho.startswith(static_url)
            or caminho == '/favicon.ico'
        )

        if not rotas_livres and not request.user.is_authenticated:
            return redirect(f"{login_url}?next={caminho}")

        return self.get_response(request)
