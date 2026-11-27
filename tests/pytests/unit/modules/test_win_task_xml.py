"""Test XML input handling without creating Windows scheduled tasks."""

from types import SimpleNamespace

import pytest

import salt.modules.win_task as win_task
from salt.exceptions import ArgumentValueError, CommandExecutionError
from tests.support.mock import MagicMock, patch


@pytest.fixture
def task_folder():
    service = MagicMock()
    com = SimpleNamespace(
        client=SimpleNamespace(Dispatch=MagicMock(return_value=service))
    )
    with patch.object(
        win_task, "list_tasks", side_effect=[[], ["Example"]]
    ), patch.object(win_task.salt.utils.winapi, "Com", MagicMock()), patch.object(
        win_task, "win32com", com, create=True
    ):
        yield service.GetFolder.return_value


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16"])
def test_create_task_from_xml_reads_file(tmp_path, task_folder, encoding):
    xml_text = "<Task><RegistrationInfo><Description>café</Description></RegistrationInfo></Task>"
    xml_path = tmp_path / "task.xml"
    xml_path.write_text(xml_text, encoding=encoding)

    assert (
        win_task.create_task_from_xml(
            "Example", xml_path=str(xml_path), xml_text="ignored inline XML"
        )
        is True
    )

    task_folder.RegisterTask.assert_called_once()
    args = task_folder.RegisterTask.call_args.args
    assert args[1].lstrip("\ufeff") == xml_text
    assert args[0] == "Example"
    assert args[2:] == (
        win_task.TASK_CREATE,
        "SYSTEM",
        None,
        win_task.TASK_LOGON_SERVICE_ACCOUNT,
    )


def test_create_task_from_xml_missing_file(tmp_path, task_folder):
    with pytest.raises(CommandExecutionError, match="Not a file"):
        win_task.create_task_from_xml("Example", xml_path=str(tmp_path / "missing.xml"))
    task_folder.RegisterTask.assert_not_called()


def test_create_task_from_xml_keeps_inline_text(task_folder):
    xml_text = "<Task />"
    assert win_task.create_task_from_xml("Example", xml_text=xml_text) is True
    assert task_folder.RegisterTask.call_args.args[1] == xml_text


def test_create_task_from_xml_requires_input(task_folder):
    with pytest.raises(ArgumentValueError, match="Must specify either"):
        win_task.create_task_from_xml("Example")
    task_folder.RegisterTask.assert_not_called()
