"""Shared result types. Every number carries where it came from."""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class Flag:
    severity: str  # "error" stops trust in a number; "warning" needs a human look; "info" is context
    source: str  # "rent_roll" or "t12"
    message: str
    ref: str = ""  # cell reference, when there is one


@dataclass
class Metric:
    name: str
    value: float | None
    basis: str  # plain-English: how it was computed and from which cells


@dataclass
class Result:
    metrics: list[Metric] = field(default_factory=list)
    flags: list[Flag] = field(default_factory=list)

    def metric(self, name: str) -> float | None:
        for m in self.metrics:
            if m.name == name:
                return m.value
        raise KeyError(name)
