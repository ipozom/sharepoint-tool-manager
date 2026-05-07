from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path

from .errors import ConfigurationError


SUPPORTED_COMMANDS = {"fetch", "validate", "extract", "compare"}
ALLOWED_ARGUMENTS = {
    "fetch": {"share_url", "site_host", "site_path", "drive_id", "item_path", "output"},
    "validate": {"workbook", "contract"},
    "extract": {"workbook", "worksheet", "output"},
    "compare": {"before_workbook", "after_workbook", "worksheet", "key_column", "output"},
}
REQUIRED_ARGUMENTS = {
    "fetch": {"output"},
    "validate": {"workbook", "contract"},
    "extract": {"workbook", "worksheet"},
    "compare": {"before_workbook", "after_workbook", "worksheet", "key_column"},
}
PATH_ARGUMENTS = {
    "fetch": {"output"},
    "validate": {"workbook", "contract"},
    "extract": {"workbook", "output"},
    "compare": {"before_workbook", "after_workbook", "output"},
}
OPTIONAL_ARGUMENT_DEFAULTS = {
    "extract": {"output": None},
    "compare": {"output": None},
}


@dataclass(frozen=True)
class RunnerDefinition:
    name: str
    command: str
    arguments: dict[str, object]


class RunnerCatalog:
    def __init__(self, runners: dict[str, RunnerDefinition]) -> None:
        self._runners = runners

    @classmethod
    def from_file(cls, config_path: Path) -> "RunnerCatalog":
        try:
            payload = json.loads(config_path.read_text(encoding="utf-8"))
        except FileNotFoundError as exc:
            raise ConfigurationError(f"Runner config file not found: {config_path}") from exc
        except json.JSONDecodeError as exc:
            raise ConfigurationError(f"Runner config file is not valid JSON: {config_path}") from exc

        runner_payload = payload.get("runners")
        if not isinstance(runner_payload, dict) or not runner_payload:
            raise ConfigurationError("Runner config must define a non-empty 'runners' object")

        runners = {
            runner_name: _parse_runner_definition(
                name=runner_name,
                payload=runner_definition,
                base_dir=config_path.parent,
            )
            for runner_name, runner_definition in runner_payload.items()
        }
        return cls(runners=runners)

    def get_namespace(self, runner_name: str) -> argparse.Namespace:
        runner = self._runners.get(runner_name)
        if runner is None:
            available_runners = ", ".join(sorted(self._runners))
            raise ConfigurationError(
                f"Unknown runner '{runner_name}'. Available runners: {available_runners}"
            )
        return argparse.Namespace(command=runner.command, **runner.arguments)


def _parse_runner_definition(name: str, payload: object, base_dir: Path) -> RunnerDefinition:
    if not isinstance(payload, dict):
        raise ConfigurationError(f"Runner '{name}' must be defined as an object")

    command = str(payload.get("command", "")).strip()
    if command not in SUPPORTED_COMMANDS:
        supported_commands = ", ".join(sorted(SUPPORTED_COMMANDS))
        raise ConfigurationError(
            f"Runner '{name}' uses unsupported command '{command}'. Supported commands: {supported_commands}"
        )

    normalized_payload = {
        _normalize_option_name(argument_name): argument_value
        for argument_name, argument_value in payload.items()
        if argument_name != "command"
    }

    argument_keys = set(normalized_payload)
    missing_arguments = sorted(REQUIRED_ARGUMENTS[command] - argument_keys)
    if missing_arguments:
        raise ConfigurationError(
            f"Runner '{name}' is missing required arguments for '{command}': {', '.join(missing_arguments)}"
        )

    if command == "fetch":
        _validate_fetch_arguments(name=name, argument_keys=argument_keys)

    unexpected_arguments = sorted(argument_keys - ALLOWED_ARGUMENTS[command])
    if unexpected_arguments:
        raise ConfigurationError(
            f"Runner '{name}' has unexpected arguments for '{command}': {', '.join(unexpected_arguments)}"
        )

    arguments: dict[str, object] = {}
    for argument_name in ALLOWED_ARGUMENTS[command]:
        if argument_name in normalized_payload:
            arguments[argument_name] = _normalize_argument(
                command=command,
                argument_name=argument_name,
                argument_value=normalized_payload[argument_name],
                base_dir=base_dir,
            )

    for argument_name, default_value in OPTIONAL_ARGUMENT_DEFAULTS.get(command, {}).items():
        arguments.setdefault(argument_name, default_value)

    return RunnerDefinition(name=name, command=command, arguments=arguments)


def _normalize_option_name(argument_name: str) -> str:
    return argument_name.replace("-", "_")


def _validate_fetch_arguments(name: str, argument_keys: set[str]) -> None:
    has_share_url = "share_url" in argument_keys
    has_path_mode_arguments = {"site_host", "site_path", "drive_id", "item_path"}.issubset(argument_keys)

    if has_share_url:
        return
    if has_path_mode_arguments:
        return

    raise ConfigurationError(
        f"Runner '{name}' must define either 'share_url' or all of 'site_host', 'site_path', 'drive_id', 'item_path'"
    )


def _normalize_argument(command: str, argument_name: str, argument_value: object, base_dir: Path) -> object:
    if argument_name in PATH_ARGUMENTS[command]:
        if not isinstance(argument_value, str) or not argument_value.strip():
            raise ConfigurationError(
                f"Runner argument '{argument_name}' for command '{command}' must be a non-empty string path"
            )
        path_value = Path(argument_value)
        if not path_value.is_absolute():
            path_value = base_dir / path_value
        return path_value

    if not isinstance(argument_value, str) or not argument_value.strip():
        raise ConfigurationError(
            f"Runner argument '{argument_name}' for command '{command}' must be a non-empty string"
        )
    return argument_value.strip()