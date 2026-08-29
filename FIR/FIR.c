#include "FIR.h"
#include <string.h>

float32_t FIR_Buf[FIR_BUF_LEN];                           // FIR 原地滤波缓冲区

typedef struct
{
    const float32_t *coeffs;                              // 当前滤波器的系数
    uint16_t num_taps;                                    // 当前滤波器的抽头数
} FIR_Filter_Config_t;

/* 滤波器系数表 */
static const float32_t FIR_LowPass_520K_680K_Coeffs[FIR_MAX_NUM_TAPS] =
{
    -0.0005421284004f, -0.001097848522f, -0.0008444574196f, -0.001206304994f, -0.0008959739353f,
    -0.0006283413968f, -6.721116279e-06f, 0.000595109479f, 0.001180218649f, 0.001487208065f,
    0.001443573623f, 0.0009676425834f, 0.0001434289006f, -0.0008650348755f, -0.00179303356f,
    -0.00236720941f, -0.002364132553f, -0.001694795792f, -0.0004440735793f, 0.00112164882f,
    0.00260683056f, 0.003579213051f, 0.003688315628f, 0.002778565977f, 0.0009600918274f,
    -0.001382141956f, -0.003662561765f, -0.005230911542f, -0.005548757501f, -0.004356331192f,
    -0.001783107757f, 0.001635562745f, 0.00505540194f, 0.007518706843f, 0.008207257837f,
    0.00668916665f, 0.003089798614f, -0.001868200954f, -0.00698556751f, -0.01085476764f,
    -0.01221944205f, -0.01033901423f, -0.005264440086f, 0.002066016197f, 0.009952519089f,
    0.01628335565f, 0.01903597824f, 0.01682870835f, 0.009384595789f, -0.002216828754f,
    -0.01558900066f, -0.02740281262f, -0.03402093798f, -0.03227438778f, -0.02021705918f,
    0.002312317723f, 0.03346424922f, 0.06955679506f, 0.1056488454f, 0.1363994777f,
    0.1570502818f, 0.1643228233f, 0.1570502818f, 0.1363994777f, 0.1056488454f,
    0.06955679506f, 0.03346424922f, 0.002312317723f, -0.02021705918f, -0.03227438778f,
    -0.03402093798f, -0.02740281262f, -0.01558900066f, -0.002216828754f, 0.009384595789f,
    0.01682870835f, 0.01903597824f, 0.01628335565f, 0.009952519089f, 0.002066016197f,
    -0.005264440086f, -0.01033901423f, -0.01221944205f, -0.01085476764f, -0.00698556751f,
    -0.001868200954f, 0.003089798614f, 0.00668916665f, 0.008207257837f, 0.007518706843f,
    0.00505540194f, 0.001635562745f, -0.001783107757f, -0.004356331192f, -0.005548757501f,
    -0.005230911542f, -0.003662561765f, -0.001382141956f, 0.0009600918274f, 0.002778565977f,
    0.003688315628f, 0.003579213051f, 0.00260683056f, 0.00112164882f, -0.0004440735793f,
    -0.001694795792f, -0.002364132553f, -0.00236720941f, -0.00179303356f, -0.0008650348755f,
    0.0001434289006f, 0.0009676425834f, 0.001443573623f, 0.001487208065f, 0.001180218649f,
    0.000595109479f, -6.721116279e-06f, -0.0006283413968f, -0.0008959739353f, -0.001206304994f,
    -0.0008444574196f, -0.001097848522f, -0.0005421284004f,
};

static const FIR_Filter_Config_t FIR_Filter_Configs[FIR_FILTER_COUNT] =
{
    {FIR_LowPass_520K_680K_Coeffs, FIR_MAX_NUM_TAPS},
};

static arm_fir_instance_f32 FIR_Instance;                                  // CMSIS-DSP FIR 实例
static float32_t FIR_State[FIR_MAX_NUM_TAPS + FIR_BLOCK_SIZE - 1U];         // FIR 历史状态和分块工作区
static FIR_Filter_Type_t FIR_Current_Filter = FIR_FILTER_COUNT;             // 当前已装载系数的滤波器类型

static bool FIR_SelectFilter(FIR_Filter_Type_t filter_type)
{
    const FIR_Filter_Config_t *config;

    if(filter_type >= FIR_FILTER_COUNT) return false;
    if(filter_type == FIR_Current_Filter) return true;

    config = &FIR_Filter_Configs[filter_type];
    if(config->num_taps > FIR_MAX_NUM_TAPS) return false;
    arm_fir_init_f32(&FIR_Instance,
                     config->num_taps,
                     (float32_t *)config->coeffs,
                     FIR_State,
                     FIR_BLOCK_SIZE);
    FIR_Current_Filter = filter_type;
    return true;
}

void FIR_Init(void)
{
    FIR_Current_Filter = FIR_FILTER_COUNT;
    FIR_SelectFilter(FIR_FILTER_LOWPASS_520K_680K);
}

bool FIR_Process(const float32_t *input_data, uint16_t length,
                 FIR_Filter_Type_t filter_type)
{
    uint32_t offset = 0U;
    uint32_t block_size;

    if((input_data == NULL) || (length == 0U) || (length > FIR_BUF_LEN)) return false;
    if(!FIR_SelectFilter(filter_type)) return false;

    if(input_data != FIR_Buf)
    {
        memcpy(FIR_Buf, input_data, (uint32_t)length * sizeof(float32_t));
    }

    while(offset < length)
    {
        block_size = (uint32_t)length - offset;
        if(block_size > FIR_BLOCK_SIZE) block_size = FIR_BLOCK_SIZE;

        arm_fir_f32(&FIR_Instance,
                    &FIR_Buf[offset],
                    &FIR_Buf[offset],
                    block_size);
        offset += block_size;
    }

    return true;
}
