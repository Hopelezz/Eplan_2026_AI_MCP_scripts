"""
Macro actions.
"""
from typing import Optional


from ._base import _get_connected_manager, _build_action


def generate_macros(
    project_name: Optional[str] = None,
    destination_path: Optional[str] = None,
    scheme: Optional[str] = None
) -> dict:
    """
    Generate macros from project.
    Action: generatemacros
    """
    manager, error = _get_connected_manager()
    if error:
        return error
    assert manager is not None

    action = _build_action(
        "generatemacros",
        PROJECTNAME=project_name,
        DESTINATIONPATH=destination_path,
        SCHEME=scheme
    )
    return manager.execute_action(action)


def prepare_macros(project_name: Optional[str] = None) -> dict:
    """
    Prepare project for macro generation.
    Action: preparemacros
    """
    manager, error = _get_connected_manager()
    if error:
        return error
    assert manager is not None

    action = _build_action(
        "preparemacros",
        PROJECTNAME=project_name
    )
    return manager.execute_action(action)


def update_macros(project_path: Optional[str] = None) -> dict:
    """
    Update macros in project.
    Action: XGedUpdateMacroAction
    """
    manager, error = _get_connected_manager()
    if error:
        return error
    assert manager is not None

    action = _build_action(
        "XGedUpdateMacroAction",
        PROJECTPATH=project_path
    )
    return manager.execute_action(action)
