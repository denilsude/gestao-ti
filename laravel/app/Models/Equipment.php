<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;
use Illuminate\Database\Eloquent\Relations\HasMany;
use Illuminate\Database\Eloquent\Relations\HasOne;

class Equipment extends Model
{
    protected $table = 'equipments';

    protected $fillable = [
        'tombo', 'specifications', 'obs', 'types_equip_id',
        'manufacturer_id', 'situation_id', 'serial_number',
        'model', 'purchase_value', 'purchase_date', 'warranty',
        'created_by', 'updated_by',
    ];

    protected $casts = [
        'warranty'       => 'date',
        'purchase_date'  => 'date',
        'purchase_value' => 'decimal:2',
    ];

    public function typeEquip(): BelongsTo
    {
        return $this->belongsTo(TypeEquip::class, 'types_equip_id');
    }

    public function manufacturer(): BelongsTo
    {
        return $this->belongsTo(Manufacturer::class);
    }

    public function situation(): BelongsTo
    {
        return $this->belongsTo(Situation::class);
    }

    public function createdBy(): BelongsTo
    {
        return $this->belongsTo(User::class, 'created_by');
    }

    public function updatedBy(): BelongsTo
    {
        return $this->belongsTo(User::class, 'updated_by');
    }

    public function transfer(): HasOne
    {
        return $this->hasOne(Transfer::class);
    }

    public function activeTransfer(): HasOne
    {
        return $this->hasOne(Transfer::class)->where('status', 'active');
    }

    public function transferHistories(): HasMany
    {
        return $this->hasMany(TransferHistory::class);
    }

    public function maintenances(): HasMany
    {
        return $this->hasMany(Maintenance::class);
    }

    public function responsibles(): HasMany
    {
        return $this->hasMany(EquipmentResponsible::class);
    }

    public function scopeWithFullDetails($query)
    {
        return $query->with(['typeEquip', 'manufacturer', 'situation', 'createdBy', 'updatedBy', 'activeTransfer.sector', 'activeTransfer.responsible']);
    }

    public function scopeAvailable($query)
    {
        return $query->whereDoesntHave('activeTransfer');
    }

    public function scopeTransferred($query)
    {
        return $query->whereHas('activeTransfer');
    }
}
