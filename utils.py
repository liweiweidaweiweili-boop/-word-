"""工具函数：金额大写转换等。"""


def number_to_rmb_upper(amount) -> str:
    """将数字金额转换为人民币大写。

    Args:
        amount: 数字 (int/float/str)，如 17500.50

    Returns:
        大写金额字符串，如 "壹万柒仟伍佰元伍角"
    """
    if isinstance(amount, str):
        amount = amount.replace(',', '').replace('，', '').strip()
        try:
            amount = float(amount)
        except ValueError:
            return amount

    if amount == 0:
        return "零元整"

    digits = "零壹贰叁肆伍陆柒捌玖"
    units_int = ["", "拾", "佰", "仟"]
    units_big = ["", "万", "亿", "万亿"]

    # 分离整数和小数
    int_part = int(abs(amount))
    decimal_part = round(abs(amount) - int_part, 2)
    jiao = int(decimal_part * 10) % 10
    fen = int(decimal_part * 100) % 10

    result = ""

    # 处理整数部分
    if int_part == 0:
        result = "零"
    else:
        int_str = str(int_part)
        length = len(int_str)

        # 从右往左每 4 位一组（万、亿）
        groups = []
        for i in range(0, length, 4):
            groups.insert(0, int_str[max(0, length - i - 4):length - i])

        for g_idx, group in enumerate(groups):
            group_result = ""
            group_len = len(group)

            for i, ch in enumerate(group):
                n = int(ch)
                pos = group_len - 1 - i  # 0=个位, 1=十位, 2=佰位, 3=仟位

                if n == 0:
                    # 零不加单位（如20450→贰万零肆佰伍拾，而非贰万零仟肆佰伍拾）
                    if i < group_len - 1 and group[i + 1:] != '0' * (group_len - i - 1):
                        if group_result and group_result[-1] != "零":
                            group_result += "零"
                else:
                    group_result += digits[n] + units_int[pos]

            # 去掉末尾的"零"
            group_result = group_result.rstrip("零")

            if group_result:
                big_unit_idx = len(groups) - 1 - g_idx
                result += group_result + units_big[big_unit_idx % 4]

    result += "元"

    # 处理小数部分
    if jiao == 0 and fen == 0:
        result += "整"
    else:
        if jiao > 0:
            result += digits[jiao] + "角"
        else:
            result += "零"
        if fen > 0:
            result += digits[fen] + "分"

    # 负数
    if amount < 0:
        result = "负" + result

    return result
