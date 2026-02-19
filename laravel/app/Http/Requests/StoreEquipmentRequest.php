<?php

namespace App\Http\Requests;

use Illuminate\Foundation\Http\FormRequest;

class StoreEquipmentRequest extends FormRequest
{
    public function authorize(): bool
    {
        return true;
    }

    public function rules(): array
    {
        return [
            'tombo'           => ['required', 'integer', 'min:1'],
            'specifications'  => ['required', 'string', 'max:250'],
            'obs'             => ['nullable', 'string', 'max:250'],
            'types_equip_id'  => ['required', 'integer', 'exists:types_equips,id'],
            'manufacturer_id' => ['required', 'integer', 'exists:manufacturers,id'],
            'situation_id'    => ['required', 'integer', 'exists:situations,id'],
            'serial_number'   => ['nullable', 'string', 'max:100'],
            'model'           => ['nullable', 'string', 'max:100'],
            'purchase_value'  => ['nullable', 'numeric', 'min:0'],
            'purchase_date'   => ['nullable', 'date'],
            'warranty'        => ['nullable', 'date'],
        ];
    }

    public function messages(): array
    {
        return [
            'tombo.required'           => 'O número de tombo é obrigatório.',
            'tombo.integer'            => 'O tombo deve ser um número inteiro.',
            'specifications.required'  => 'As especificações são obrigatórias.',
            'types_equip_id.required'  => 'O tipo de equipamento é obrigatório.',
            'types_equip_id.exists'    => 'Tipo de equipamento inválido.',
            'manufacturer_id.required' => 'O fabricante é obrigatório.',
            'manufacturer_id.exists'   => 'Fabricante inválido.',
            'situation_id.required'    => 'A situação é obrigatória.',
            'situation_id.exists'      => 'Situação inválida.',
        ];
    }
}
