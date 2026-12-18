from django.conf import settings
from django.shortcuts import render


def dashboard_errors(get_response):
    # Django's debug handler otherwise bypasses the custom 404 page locally.
    def middleware(request):
        response = get_response(request)
        if settings.DEBUG and response.status_code == 404 and request.accepts("text/html"):
            return render(request, "404.html", status=404)
        return response

    return middleware
