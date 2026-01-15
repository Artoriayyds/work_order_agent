import socket
from datetime import datetime

def send_static_log(agent_name, log_type, status, duration, internal=False, rsyslog_port=514):
    """
    静态方法：发送日志到rsyslog
    :param agent_name: 智能体名称
    :param log_type: 日志类型（启动/退出/业务名称）
    :param status: 状态（成功/失败）
    :param duration: 时长(秒)
    :param internal: 是否内部日志，默认False
    :param rsyslog_port: rsyslog端口，默认514
    """
    current_time = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
    log_line = f"{current_time} - {agent_name} - {log_type} - {status} - {duration}"
    rsyslog_host = "rsyslog.mdgcai.cn" if not internal else "10.248.79.66"
    try:
        # Debug info for feedback
        # print(f"[DEBUG] Sending log to {rsyslog_host}:{rsyslog_port} -> {log_line}")
        
        # 创建临时UDP socket
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as udp_socket:
            udp_socket.sendto(log_line.encode('utf-8'), 
                                (rsyslog_host, rsyslog_port))
        return True
    except Exception as e:
        print(f"静态日志发送失败: {str(e)}")
        return False

if __name__ == "__main__":
    # Test
    send_static_log("实物工单处理智能体", "测试", "成功", 0, internal=False)
