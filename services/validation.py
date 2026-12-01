from dataclasses import dataclass

@dataclass
class IssueDraft:
    severity: str
    error_code: str
    description: str


def validate_preparation(plan_qty, fact_qty, employee=None):
    issues = []
    if not employee or not str(employee).strip():
        issues.append(IssueDraft("incomplete", "MISSING_EMPLOYEE", "Не указан сотрудник."))
    if plan_qty is None:
        issues.append(IssueDraft("error", "MISSING_PLAN", "Не заполнен план заготовки."))
    elif plan_qty < 0:
        issues.append(IssueDraft("error", "NEGATIVE_PLAN", "Плановое количество не может быть отрицательным."))
    if fact_qty is None:
        issues.append(IssueDraft("incomplete", "MISSING_FACT", "Не заполнено фактическое количество."))
    elif fact_qty < 0:
        issues.append(IssueDraft("error", "NEGATIVE_FACT", "Фактическое количество не может быть отрицательным."))
    if plan_qty is not None and fact_qty is not None and plan_qty >= 0 and fact_qty >= 0:
        if plan_qty == 0 and fact_qty > 0:
            issues.append(IssueDraft("warning", "FACT_WITH_ZERO_PLAN", "Факт указан при нулевом плане; запись исключена из расчёта выполнения."))
        elif plan_qty > 0 and fact_qty > plan_qty * 1.5:
            issues.append(IssueDraft("warning", "FACT_OVER_150", "Факт превышает 150% плана."))
    return issues


def validate_welding(need_qty):
    issues = []
    if need_qty is None:
        issues.append(IssueDraft("incomplete", "MISSING_NEED", "Не указана потребность сварки."))
    elif need_qty < 0:
        issues.append(IssueDraft("error", "NEGATIVE_NEED", "Потребность сварки не может быть отрицательной."))
    return issues


def validate_documentation(plan_docs, fact_docs, employee=None):
    issues = []
    if not employee or not str(employee).strip():
        issues.append(IssueDraft("incomplete", "MISSING_EMPLOYEE", "Не указан сотрудник."))
    if plan_docs is None:
        issues.append(IssueDraft("error", "MISSING_PLAN", "Не заполнен план документов."))
    elif plan_docs < 0:
        issues.append(IssueDraft("error", "NEGATIVE_PLAN", "План документов не может быть отрицательным."))
    if fact_docs is None:
        issues.append(IssueDraft("incomplete", "MISSING_FACT", "Не заполнен факт документов."))
    elif fact_docs < 0:
        issues.append(IssueDraft("error", "NEGATIVE_FACT", "Факт документов не может быть отрицательным."))
    if plan_docs is not None and fact_docs is not None and plan_docs >= 0 and fact_docs >= 0 and plan_docs == 0 and fact_docs > 0:
        issues.append(IssueDraft("warning", "FACT_WITH_ZERO_PLAN", "Факт указан при нулевом плане; запись исключена из расчёта выполнения."))
    return issues
