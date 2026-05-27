RENDERERS = {}


def register_renderer(renderer_type):

    def decorator(renderer_class):

        RENDERERS[renderer_type] = renderer_class

        return renderer_class

    return decorator