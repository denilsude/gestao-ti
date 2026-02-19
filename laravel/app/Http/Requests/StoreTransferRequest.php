<?php

namespace App\Http\Requests;

use Illuminate\Foundation\Http\FormRequest;

class StoreTransferRequest extends FormRequest
{
    public function authorize(): bool
    {
        return true;
    }

    public function rules(): array
    {
        return [
            'equipment_id'     => ['required', 'integer', 'exists:equipments,id'],
            'responsible_user' => ['required', 'string', 'max:100'],
            'sector_id'        => ['required', 'integer', 'exists:sectors,id'],
            'transfer_date'    => ['required', 'date'],
            'notes'            => ['nullable', 'string', 'max:255'],
        ];
    }

    public function messages(): array
    {
        return [
            'equipment_id.required'     => 'O equipamento é obrigatório.',
            'equipment_id.exists'       => 'Equipamento não encontrado.',
            'responsible_user.required' => 'O responsável é obrigatório.',
            'sector_id.required'        => 'O setor é obrigatório.',
            'sector_id.exists'          => 'Setor inválido.',
            'transfer_date.required'    => 'A data de transferência é obrigatória.',
        ];
    }
}
