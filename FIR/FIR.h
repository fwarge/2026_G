#ifndef FIR_H
#define FIR_H

#include "main.h"
#include "FFT.h"

/*注意事项
*存储新的滤波器类型必须修改 FIR_Filter_Type_t
*
*/

/* FIR 滤波相关参数 */
#define FIR_BUF_LEN             (ADCs_SAMPLE_POINTS)    // FIR 缓冲区大小跟随采样点数
// #define FIR_BUF_LEN             (1024U)              // 自定义FIR 缓冲区大小
#define FIR_BLOCK_SIZE          (256U)                  // CMSIS-DSP 内部分块运算点数,不改变总采样点数
#define FIR_MAX_NUM_TAPS        (123U)                  // 当前所有 FIR 滤波器中的最大抽头数

/* FIR 滤波器类型 */
typedef enum
{
    FIR_FILTER_LOWPASS_520K_680K = 0U,                  // 等波纹低通 Fs=7.2M Fpass=520K Fstop=680K
    FIR_FILTER_COUNT,                                   // 滤波器类型总数
} FIR_Filter_Type_t;

extern float32_t FIR_Buf[FIR_BUF_LEN];                 // FIR 原地滤波缓冲区

void FIR_Init(void);                                   // 初始化 FIR 实例及状态
bool FIR_Process(const float32_t *input_data, uint16_t length,
                 FIR_Filter_Type_t filter_type);       // FIR 滤波接口

#endif /* FIR_H */
