<?php

namespace App\Domain\Equipment\Entities;

class Equipment
{
    public function __construct(
        public readonly ?int    $id,
        public readonly int     $tombo,
        public readonly string  $specifications,
        public readonly ?string $obs,
        public readonly int     $typesEquipId,
        public readonly int     $manufacturerId,
        public readonly int     $situationId,
        public readonly ?string $serialNumber,
        public readonly ?string $model,
        public readonly ?float  $purchaseValue,
        public readonly ?string $purchaseDate,
        public readonly ?string $warranty,
        public readonly int     $createdBy,
        public readonly ?int    $updatedBy = null,
    ) {}

    public static function fromArray(array $data): self
    {
        return new self(
            id:             $data['id'] ?? null,
            tombo:          $data['tombo'],
            specifications: $data['specifications'],
            obs:            $data['obs'] ?? null,
            typesEquipId:   $data['types_equip_id'],
            manufacturerId: $data['manufacturer_id'],
            situationId:    $data['situation_id'],
            serialNumber:   $data['serial_number'] ?? null,
            model:          $data['model'] ?? null,
            purchaseValue:  $data['purchase_value'] ?? null,
            purchaseDate:   $data['purchase_date'] ?? null,
            warranty:       $data['warranty'] ?? null,
            createdBy:      $data['created_by'],
            updatedBy:      $data['updated_by'] ?? null,
        );
    }

    public function toArray(): array
    {
        return [
            'tombo'           => $this->tombo,
            'specifications'  => $this->specifications,
            'obs'             => $this->obs,
            'types_equip_id'  => $this->typesEquipId,
            'manufacturer_id' => $this->manufacturerId,
            'situation_id'    => $this->situationId,
            'serial_number'   => $this->serialNumber,
            'model'           => $this->model,
            'purchase_value'  => $this->purchaseValue,
            'purchase_date'   => $this->purchaseDate,
            'warranty'        => $this->warranty,
            'created_by'      => $this->createdBy,
            'updated_by'      => $this->updatedBy,
        ];
    }
}
