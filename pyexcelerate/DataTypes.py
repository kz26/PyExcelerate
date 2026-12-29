import decimal
import warnings
from datetime import date, datetime, time

import six
from typing import Any, Union

try:
    import numpy as np

    HAS_NUMPY = True
except:
    HAS_NUMPY = False


class DataTypes(object):
    BOOLEAN = 0
    DATE = 1
    ERROR = 2
    INLINE_STRING = 3
    NUMBER = 4
    SHARED_STRING = 5
    STRING = 6
    FORMULA = 7
    EXCEL_BASE_DATE = datetime(1900, 1, 1, 0, 0, 0)

    _numberTypes = six.integer_types + (float, complex, decimal.Decimal)

    @staticmethod
    def get_type(value: Any) -> int:
        # Using value.__class__ over isinstance for speed
        if value.__class__ in six.string_types:
            if len(value) > 0 and value[0] == "=":
                return DataTypes.FORMULA
            else:
                return DataTypes.INLINE_STRING
        # not using in (int, float, long, complex) for speed
        elif value.__class__ == bool:
            return DataTypes.BOOLEAN
        elif value.__class__ in DataTypes._numberTypes:
            return DataTypes.NUMBER
        # fall back to the slower isinstance
        elif isinstance(value, six.string_types):
            if len(value) > 0 and value[0] == "=":
                return DataTypes.FORMULA
            else:
                return DataTypes.INLINE_STRING
        elif isinstance(value, bool):
            return DataTypes.BOOLEAN
        elif isinstance(value, DataTypes._numberTypes):
            return DataTypes.NUMBER
        elif HAS_NUMPY and isinstance(value, np.datetime64):
            return DataTypes.DATE
        elif HAS_NUMPY and isinstance(value, np.timedelta64):
            # A subclass of np.integer, but text like datetime.timedelta
            return DataTypes.ERROR
        elif HAS_NUMPY and isinstance(
            value, (np.floating, np.integer, np.complexfloating, np.unsignedinteger)
        ):
            return DataTypes.NUMBER
        elif HAS_NUMPY and isinstance(value, np.bool_):
            return DataTypes.BOOLEAN
        elif isinstance(value, (datetime, date, time)):
            return DataTypes.DATE
        else:
            return DataTypes.ERROR

    @staticmethod
    def to_string(value: Any) -> str:
        if (
            HAS_NUMPY
            and isinstance(value, np.timedelta64)
            and not np.isnat(value)
        ):
            # "2:00:00" instead of "7200000000 microseconds"
            value = value.astype("timedelta64[us]").item()
        return str(value)

    @staticmethod
    def to_excel_date(d: Union[datetime, date, time]) -> float:
        if HAS_NUMPY and isinstance(d, np.datetime64):
            # nan for numpy.datetime64("NaT")
            days = (d - np.datetime64("1900-01-01")) / np.timedelta64(1, "D")
            excel_date = float(days) + 1
            return excel_date + (excel_date >= 60)
        elif isinstance(d, datetime):
            if d.tzinfo is not None:
                warnings.warn(
                    "Excel does not support timestamps with time zone information. Time zones will be ignored."
                )
            delta = d.replace(tzinfo=None) - DataTypes.EXCEL_BASE_DATE
            excel_date = (
                delta.days
                + (float(delta.seconds) + float(delta.microseconds) / 1e6)
                / (60 * 60 * 24)
                + 1
            )
            # Excel counts a nonexistent 1900-02-29 as serial 60, so shift
            # 1900-03-01 and later, but not a time later on 1900-02-28
            return excel_date + (excel_date >= 60)
        elif isinstance(d, date):
            # this is why python sucks >.<
            return DataTypes.to_excel_date(datetime(*(d.timetuple()[:6])))
        elif isinstance(d, time):
            return (
                DataTypes.to_excel_date(
                    datetime(
                        *(DataTypes.EXCEL_BASE_DATE.timetuple()[:3]),
                        hour=d.hour,
                        minute=d.minute,
                        second=d.second,
                        microsecond=d.microsecond
                    )
                )
                - 1
            )
