class CapacitorSpecManager:
    def __init__(self, df):
        self.df = df
        self.volt=50
        self.Metric_package=None
        self.British_package=None
        self.Digital_value=None
        self.Direct_value=None
        self.Tolerance_Accuracy=None
        self.Explicit_Tolerance=None

class RESISTORSpecManager:
    def __init__(self, df):
        self.df = df
        self.volt=None
        self.Metric_package=None
        self.British_package=None
        self.Digital_value=None
        self.Direct_value=None
        self.Tolerance_Accuracy=None
        self.Explicit_Tolerance=None

class DIODESpecManager:
    def __init__(self, df):
        self.df = df

        # 型号
        self.Part_Number = None

        # 类型
        self.Diode_Type = None
        # rectifier / schottky / zener / tvs / switching

        # 反向耐压
        self.Reverse_Voltage = None

        # 正向电流
        self.Forward_Current = None

        # 功率
        self.Power = None

        # 封装
        self.Metric_package = None
        self.British_package = None

        # 正向压降
        self.Forward_Voltage = None

class TransistorSpecManager:
    def __init__(self, df):
        self.df = df

        # 型号
        self.Part_Number = None

        # 管型
        self.Transistor_Type = None
        # NPN / PNP

        # 最大集电极电压
        self.Collector_Emitter_Voltage = None

        # 最大集电极电流
        self.Collector_Current = None

        # 功率
        self.Power_Dissipation = None

        # 电流放大倍数
        self.HFE = None

        # 封装
        self.Metric_package = None
        self.British_package = None

class MOSFETSpecManager:
    def __init__(self, df):
        self.df = df

        # 型号
        self.Part_Number = None

        # 管型
        self.MOS_Type = None
        # N-Channel / P-Channel

        # 漏源电压
        self.Drain_Source_Voltage = None

        # 漏极电流
        self.Drain_Current = None

        # 导通电阻
        self.Rds_on = None

        # 栅极电压
        self.Gate_Voltage = None

        # 功率
        self.Power_Dissipation = None

        # 封装
        self.Metric_package = None
        self.British_package = None