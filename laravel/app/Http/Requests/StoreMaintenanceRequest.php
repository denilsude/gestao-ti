<?php

namespace App\Http\Requests;

use Illuminate\Foundation\Http\FormRequest;

class StoreMaintenanceRequest extends FormRequest
{
    public function authorize(): bool
    {
        return true;
    }

    public function rules(): array
    {
        return [
            'equipment_id'        => ['required', 'integer', 'exists:equipments,id'],
            'maintenance_type_id' => ['required', 'integer', 'exists:maintenance_types,id'],
            'description'         => ['nullable', 'string', 'max:500'],
            'technician'          => ['nullable', 'string', 'max:150'],
            'company_service'     => ['nullable', 'string', 'max:150'],
            'status'              => ['required', 'in:agendada,em_andamento,concluida,cancelada'],
            'scheduled_date'      => ['required', 'date'],
            'completed_date'      => ['nullable', 'date', 'after_or_equal:scheduled_date'],
            'cost'                => ['nullable', 'numeric', 'min:0'],
            'notes'               => ['nullable', 'string'],
        ];
    }

    public function messages(): array
    {
        return [
            'equipment_id.required'        => 'O equipamento é obrigatório.',
            'maintenance_type_id.required' => 'O tipo de manutenção é obrigatório.',
            'scheduled_date.required'      => 'A data agendada é obrigatória.',
            'status.in'                    => 'Status inválido.',
        ];
    }
}
